# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Dot-sourced by Measure-ReleaseRehearsal.ps1: the phases of the rehearsal's practice cases - a chat of Claude Code or
    Codex that is open across an update, the update after that one, an Outlook that is busy, a full disk, another Windows
    user. Defines functions; runs nothing.

.DESCRIPTION
    The cases OpenChat, NextUpdate, BusyPc and OtherPc of Testbed/host/Invoke-ReleaseRehearsal.ps1, which run only when
    -Cases names them (2026-12-29). Docs/live-tier-on-the-vm.md section 4.19 has what each case is and what it showed.

    THE CHATS ARE THE REAL PROGRAMS, never logged in. The guest has no network; they ask OpenChat.cs, on the guest, for
    what the model says, and it says two things only: "call the mail tool", and what the tool answered. So a chat here
    does what a person's does, but for the words of the model. Four ways a person has one:
      terminal   Claude Code in a terminal window, typed into
      editor     Claude Code as its VS Code extension and its SDK run it: no window, a line of JSON per question
      codex      Codex in a terminal window
      codexapp   Codex as its own app and its editor extension run it: codex app-server
    "terminal" and "codex" are asked by keys put into their console, and what stands in their window is read back from it.

    THE PHASES:
      PracticeGround   elevated, after Prepare: OpenChat compiled, the two AI apps told where it is, a task for an Outlook
                       that runs as administrator; for the case OtherPc the other user, and .NET for the whole machine.
      ChatUpdate       after FirstStart or KeptInstaller, Outlook open and an update ready: every chat reads mail, Outlook is
                       closed, the update installs itself, and each chat is asked again.
      NextReady        the candidate installed, an older .NET runtime under it, and a later version ready to install.
      KeptInstaller    that update refused for a file in use, and taken up again without a second download.
      Meanwhile        a chat that is asked, and one that is opened, while setup has the folder empty; a mail server started
                       every two seconds during an update; two setups at once.
      FullDiskUpdate   the updater's download on a full disk, and after room was made.
      BusyOutlook      setup by double-click while Outlook has mails being written, a window of OutlookAI's or of its own that
                       waits for an answer, or runs as administrator.
      FullDisk         setup on a full disk: by hand, by itself, on a disk that fills up while it copies, with no room at all,
                       and with none for the runtime.
      MachineRuntime   a PC that has .NET 11 for every user already.
      OtherUser        a Windows user whose folder has an apostrophe in its name: OtherUserRun, run as that user.

    A CHECK SAYS WHAT A PERSON SHOULD HAVE. Where nobody knew beforehand what happens, the check still says what is wanted and
    its record what was seen, so a FAIL here is a finding to read, not always a fault.
#>

. (Join-Path $PSScriptRoot 'McpStdioClient.ps1')

$ChatPort = 8787
$ChatDir = Join-Path $Dir 'chat'
$ChatLog = Join-Path $Dir 'results\chat-stand-in.log'
$OpenChatExe = Join-Path $Dir 'state\OpenChat.exe'
$ChatKinds = @{
    terminal = 'Claude Code in a terminal'
    editor   = 'Claude Code as its VS Code extension runs it'
    codex    = 'Codex in a terminal'
    codexapp = 'Codex as its own app runs it'
}
# Claude Code's own variables: where it asks, that it needs no login for that, and nothing else over a network.
$ClaudeVariables = @{
    ANTHROPIC_BASE_URL = "http://localhost:$ChatPort"; ANTHROPIC_AUTH_TOKEN = 'the-stand-in-asks-for-none'; ENABLE_TOOL_SEARCH = 'false'
    CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC = '1'; DISABLE_AUTOUPDATER = '1'
}
# What the two apps ask a person before or between the answers; Enter is yes to each.
$AppQuestions = 'Do you trust|you trust this folder|Press Enter to continue|Enter to confirm|Choose the text style|Do you want to proceed|Do you want to allow|Press enter to confirm'
# An Outlook that runs as administrator: an elevated task has it until this file is gone, and closes it then.
$AdminOutlookTask = 'OutlookAI-OutlookAsAdministrator'
$AdminOutlookFlag = Join-Path $Dir 'state\admin-outlook'
$Ballast = Join-Path $Dir 'state\ballast'
# A Windows user whose folder has an apostrophe in its name, as "Users\O'Brien" has.
$OtherUserName = 'o''practice'
$OtherUserFile = Join-Path $Dir 'state\other-user.txt'

# =================================================================================================
# PURE DECISIONS. -SelfTest of Measure-ReleaseRehearsal.ps1 pins them.
# =================================================================================================

# Claude Code's configuration as a person has it after the first day: its welcome is behind them, and the folder is trusted.
function Add-FirstDayToClaude([string] $Json, [string] $Folder) {
    $c = $Json | ConvertFrom-Json
    $c | Add-Member -NotePropertyMembers @{ hasCompletedOnboarding = $true; lastOnboardingVersion = '99.0.0'; theme = 'dark' } -Force
    if (-not $c.PSObject.Properties['projects']) { $c | Add-Member -NotePropertyName 'projects' -NotePropertyValue ([pscustomobject]@{}) }
    foreach ($name in @($Folder, $Folder.Replace('\', '/'))) { $c.projects | Add-Member -NotePropertyName $name -NotePropertyValue ([pscustomobject]@{ hasTrustDialogAccepted = $true; hasCompletedProjectOnboarding = $true }) -Force }
    return ($c | ConvertTo-Json -Depth 20)
}

# Codex's configuration with the stand-in as its model's provider, around what is in it.
function Add-StandInToCodex([string] $Toml, [string] $Folder) {
    return (@(
            'model = "stand-in"', 'model_provider = "standin"', 'approval_policy = "never"', 'sandbox_mode = "danger-full-access"', 'check_for_update_on_startup = false', ''
            $Toml.Trim(), ''
            '[notice]', 'hide_full_access_warning = true', ''
            '[model_providers.standin]', 'name = "Stand-in"', "base_url = `"http://localhost:$ChatPort/v1`"", 'wire_api = "responses"', ''
            "[projects.'$Folder']", 'trust_level = "trusted"', '') -join "`r`n")
}

# What came of one question to a chat, from the stand-in's log: Ok is that mail was read.
function Get-Outcome([object[]] $Log, [string] $Tag, [int] $Seconds) {
    $mine = @($Log | Where-Object { $_.tag -eq $Tag })
    $end = @($mine | Where-Object { $_.did -eq 'answers' }) | Select-Object -Last 1
    $o = [ordered]@{ Tag = $Tag; Answered = [bool]$end; Ok = $false; Text = '' }
    if (-not $end) { $o.Text = "'$Tag': no answer in $Seconds s; the chat asked the model $($mine.Count) time(s)" }
    elseif (-not $end.result) { $o.Text = "'$Tag': the chat has no mail tools ($Seconds s)" }
    else {
        $o.Ok = $end.result -match 'accounts\\?"\s*:'
        $said = [string]$end.result
        if ($said.Length -gt 260) { $said = $said.Substring(0, 260) + '...' }
        $o.Text = "'$Tag': the mail tool answered $said ($Seconds s)"
    }
    return [pscustomobject]$o
}

# The first of a window's buttons a person takes: by the patterns, in their order. $Buttons are their texts.
function Select-Button([string[]] $Buttons, [string[]] $Patterns) {
    foreach ($p in $Patterns) { for ($i = 0; $i -lt $Buttons.Count; $i++) { if ($Buttons[$i].Replace('&', '') -match "^($p)") { return $i } } }
    return -1
}

function Build-OpenChat([string] $To) {
    $csc = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    return @(Invoke-NativeCommand { & $csc /nologo /target:winexe /r:System.Web.Extensions.dll "/out:$To" (Join-Path $PSScriptRoot 'OpenChat.cs') 2>&1 }) -join ' '
}
function Invoke-OpenChat([string[]] $Arguments) {
    $p = Start-Process -FilePath $OpenChatExe -ArgumentList $Arguments -PassThru
    [void]$p.Handle
    if (-not $p.WaitForExit(60000)) { $p.Kill(); return -1 }
    return $p.ExitCode
}

# The lines of JSON in a file another program is writing: the last one only once it is whole.
function Read-JsonLines([string] $Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return @() }
    $fs = New-Object System.IO.FileStream($Path, 'Open', 'Read', 'ReadWrite')
    try { $text = (New-Object System.IO.StreamReader($fs)).ReadToEnd() } finally { $fs.Dispose() }
    return @($text.Substring(0, $text.LastIndexOf("`n") + 1) -split "`r`n" | Where-Object { $_ } | ForEach-Object { $_ | ConvertFrom-Json })
}

# Part of Measure-ReleaseRehearsal.ps1's -SelfTest, on the build VM: the pure parts, and OpenChat itself, compiled and asked as
# the two apps ask it, with a console window of its own to read and to type into.
function Test-Practice {
    $c = Add-FirstDayToClaude '{"numStartups":1,"mcpServers":{"other":{"command":"x"}}}' 'C:\a\chat' | ConvertFrom-Json
    Assert-SelfTestTrue 'Claude Code''s first day is behind it, its folder trusted, and what stood there still stands' ($c.hasCompletedOnboarding -and $c.projects.'C:/a/chat'.hasTrustDialogAccepted -and $c.projects.'C:\a\chat'.hasTrustDialogAccepted -and $c.mcpServers.other.command -eq 'x' -and $c.numStartups -eq 1)
    $t = Add-StandInToCodex "[mcp_servers.other]`ncommand = 'C:\Tools\other-server.exe'`n" 'C:\a\chat'
    Assert-SelfTestTrue 'Codex has the stand-in before the first table of its own, and its servers still' ($t.IndexOf('model_provider = "standin"') -lt $t.IndexOf('[mcp_servers.other]') -and (Get-CodexEntry $t).otherServer -and $t.Contains("[projects.'C:\a\chat']"))
    Assert-SelfTestEqual 'of a message''s buttons the one that is wanted first is taken, its underlined letter left out' 1 (Select-Button @('Cancel', '&Retry', 'OK') @('Retry|Try again', 'OK'))
    Assert-SelfTestEqual 'and none where none is wanted' -1 (Select-Button @('Cancel') @('Install'))

    $OpenChatExe = Join-Path ([System.IO.Path]::GetTempPath()) "OpenChat-$PID.exe"
    $log = "$OpenChatExe.log"
    $built = Build-OpenChat $OpenChatExe
    Assert-SelfTestTrue "the stand-in for the AI services compiles $built" (Test-Path -LiteralPath $OpenChatExe)
    $port = 8788
    $service = Start-Process -FilePath $OpenChatExe -ArgumentList 'serve', $port, "`"$log`"" -PassThru
    $shell = $null
    try {
        $ask = { param($Path, $Body) $client = New-Object System.Net.WebClient; $client.Encoding = [System.Text.Encoding]::UTF8; $client.UploadString("http://localhost:$port$Path", ($Body | ConvertTo-Json -Depth 20 -Compress)) }
        $up = $false
        for ($i = 0; $i -lt 30 -and -not $up; $i++) { try { $up = (& $ask '/v1/messages/count_tokens' @{}).Contains('input_tokens') } catch { Start-Sleep -Milliseconds 500 } }
        Assert-SelfTestTrue 'it answers' $up

        $question = @{ role = 'user'; content = @(@{ type = 'text'; text = 'Which mail accounts are there? [a-1]' }) }
        $tool = @(@{ name = 'Bash' }, @{ name = 'mcp__outlookai__list_accounts' })
        $r = & $ask '/v1/messages' @{ model = 'm'; stream = $true; tools = $tool; messages = @($question) }
        Assert-SelfTestTrue 'Claude Code is told to call the mail tool, as a stream' ($r.Contains('"type":"tool_use"') -and $r.Contains('"name":"mcp__outlookai__list_accounts"') -and $r.Contains('event: message_stop') -and $r.Contains('"stop_reason":"tool_use"'))
        $result = @{ role = 'user'; content = @(@{ type = 'tool_result'; tool_use_id = 'x'; content = @(@{ type = 'text'; text = '{"accounts":[]}' }) }) }
        $r = & $ask '/v1/messages' @{ model = 'm'; tools = $tool; messages = @($question, $result) }
        Assert-SelfTestTrue 'and says what that answered, in one piece when it asked for that' (($r | ConvertFrom-Json).content[0].text -match '^The mail server says: \{"accounts":\[\]\}$')
        $slow = @{ role = 'user'; content = @(@{ type = 'tool_result'; tool_use_id = 'x'; content = '{"status":"still_running","call":"k7","hint":"x"}' }) }
        $r = (& $ask '/v1/messages' @{ model = 'm'; tools = @($tool + @{ name = 'mcp__outlookai__wait_for_result' }); messages = @($question, $slow) } | ConvertFrom-Json).content[0]
        Assert-SelfTestTrue 'a call that takes long is waited for, as the mail server''s answer says' ($r.type -eq 'tool_use' -and $r.name -eq 'mcp__outlookai__wait_for_result' -and $r.input.call -eq 'k7')
        $r = & $ask '/v1/messages' @{ model = 'm'; tools = $tool; messages = @($question, $result, @{ role = 'user'; content = 'Which mail accounts are there? [a-2]' }) }
        Assert-SelfTestTrue 'the next question is asked of the tool again' (($r | ConvertFrom-Json).content[0].type -eq 'tool_use')
        $r = & $ask '/v1/messages' @{ model = 'm'; tools = @(@{ name = 'Bash' }); messages = @(@{ role = 'user'; content = 'Which mail accounts are there? [a-3]' }) }
        Assert-SelfTestTrue 'a chat without mail tools says so' (($r | ConvertFrom-Json).content[0].text -eq 'I have no mail tools now.')

        $ns = @(@{ type = 'function'; name = 'shell' }, @{ type = 'namespace'; name = 'mcp__outlookai'; tools = @(@{ type = 'function'; name = 'list_accounts' }) })
        $codex = @{ type = 'message'; role = 'user'; content = @(@{ type = 'input_text'; text = 'Which mail accounts are there? [c-1]' }) }
        $r = & $ask '/v1/responses' @{ model = 'm'; tools = $ns; input = @($codex) }
        Assert-SelfTestTrue 'Codex is told to call it too, by the namespace it stands in' ($r.Contains('"type":"function_call"') -and $r.Contains('"namespace":"mcp__outlookai","name":"list_accounts"') -and $r.Contains('event: response.completed'))
        $r = & $ask '/v1/responses' @{ model = 'm'; tools = $ns; input = @($codex, @{ type = 'function_call_output'; call_id = 'x'; output = '{"accounts":[1]}' }) }
        Assert-SelfTestTrue 'and says what that answered' $r.Contains('The mail server says: {\"accounts\":[1]}')

        $lines = @(Read-JsonLines $log)
        Assert-SelfTestTrue 'its log tells which question got what' ((Get-Outcome $lines 'c-1' 3).Ok -and (Get-Outcome $lines 'a-1' 3).Ok -and -not (Get-Outcome $lines 'a-3' 3).Ok -and (Get-Outcome $lines 'a-3' 3).Text -match 'has no mail tools' -and -not (Get-Outcome $lines 'a-2' 3).Answered)

        $shell = Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\cmd.exe') -ArgumentList '/k', 'prompt $G' -WindowStyle Hidden -PassThru
        Start-Sleep -Seconds 2
        $typed = Invoke-OpenChat @('type', $shell.Id, [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes('echo what [a-9]?')))
        $text = ''
        for ($i = 0; $i -lt 10 -and $text -notmatch '(?m)^what \[a-9\]\?\s*$'; $i++) {
            Start-Sleep -Seconds 1
            $read = Invoke-OpenChat @('read', $shell.Id, "`"$log.txt`"")
            if (Test-Path -LiteralPath "$log.txt") { $text = [System.IO.File]::ReadAllText("$log.txt") }
        }
        Assert-SelfTestTrue "what is typed into a console window arrives, and what stands there is read (type $typed, read $read, after $i s: '$($text -replace '\s+', ' ')')" ($text -match '(?m)^> ?echo what \[a-9\]\?\s*$' -and $text -match '(?m)^what \[a-9\]\?\s*$')
    }
    finally {
        foreach ($p in @($service, $shell)) { if ($p -and -not $p.HasExited) { $p.Kill(); [void]$p.WaitForExit(5000) } }
        Remove-Item -Path "$OpenChatExe*" -Force -ErrorAction SilentlyContinue
    }
}

# =================================================================================================
# THE CHATS.
# =================================================================================================
function Start-ChatService {
    foreach ($v in $ClaudeVariables.Keys) { [Environment]::SetEnvironmentVariable($v, $ClaudeVariables[$v], 'Process') }
    $script:chatService = Start-Process -FilePath $OpenChatExe -ArgumentList 'serve', $ChatPort, "`"$ChatLog`"" -PassThru
    $script:chats = @()
    $up = Wait-Until 30 { try { [void](New-Object System.Net.WebClient).UploadString("http://localhost:$ChatPort/v1/messages/count_tokens", '{}'); $true } catch { $false } }
    if (-not $up) { throw 'the stand-in for the AI services does not answer' }
}

function Read-Console($Chat, [string] $Label) {
    $file = Join-Path $results "$Label.txt"
    $code = Invoke-OpenChat @('read', $Chat.Process.Id, "`"$file`"")
    if ($code -ne 0) { return "its window cannot be read: $code" }
    return [System.IO.File]::ReadAllText($file)
}
function Send-Line($Chat, [string] $Text) {
    $line = @('type', $Chat.Process.Id)
    if ($Text) { $line += [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($Text)) }
    $code = Invoke-OpenChat $line
    if ($code -ne 0) { Note "nothing could be typed into $($Chat.Name): $code" }
}
# What a chat without a window has written since, into its own file.
function Read-ChatStream($Chat) {
    $s = $Chat.Session
    for ($i = 0; $i -lt 500; $i++) {
        if ($null -eq $s.PendingRead) { $s.PendingRead = $s.Process.StandardOutput.ReadLineAsync() }
        if (-not $s.PendingRead.Wait(300)) { return }
        $line = $s.PendingRead.Result
        $s.PendingRead = $null
        if ($null -eq $line) { return }
        Add-Content -LiteralPath $s.Transcript -Value "<<< $line"
    }
}

# A program in a terminal window, as a person starts it there: in a shell, whose window keeps what the program said when it ended.
function Start-InTerminal($Chat, [string] $Exe, [string] $Arguments) {
    $name = [System.IO.Path]::GetFileNameWithoutExtension($Exe)
    $others = @(Get-Process -Name $name -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $Chat.Process = Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\cmd.exe') -ArgumentList "/k `"`"$Exe`" $Arguments`"" -WorkingDirectory $ChatDir -PassThru
    $Chat.App = Wait-Until 15 { @(Get-Process -Name $name -ErrorAction SilentlyContinue | Where-Object { $others -notcontains $_.Id }) | Sort-Object StartTime | Select-Object -First 1 }
    if ($Chat.App) { [void]$Chat.App.Handle }
}

# A chat as a person opens one, ready for its first question.
function Start-Chat([string] $Kind, [string] $Name = $Kind) {
    $chat = [pscustomobject]@{ Kind = $Kind; Name = $Name; Label = $ChatKinds[$Kind]; Process = $null; App = $null; Session = $null; Thread = ''; Asked = 0 }
    $script:chats += $chat
    $transcript = Join-Path $results "chat-$Name.txt"
    if ($Kind -eq 'terminal') { Start-InTerminal $chat $ClaudeExe '--allowedTools mcp__outlookai__*' }
    # Codex in a terminal keeps its chats in a background server of its own, which only an installed Codex has.
    if ($Kind -eq 'codex') { Start-InTerminal $chat $CodexExe '--no-daemon' }
    if ($Kind -eq 'editor') { $chat.Session = Start-McpStdioServer -ServerExe $ClaudeExe -ArgumentList '-p --input-format stream-json --output-format stream-json --verbose --allowedTools mcp__outlookai__*' -TimeoutSeconds 120 -Transcript $transcript -NoInitialize }
    if ($Kind -eq 'codexapp') {
        $chat.Session = Start-McpStdioServer -ServerExe $CodexExe -ArgumentList 'app-server' -TimeoutSeconds 120 -Transcript $transcript -NoInitialize
        [void](Invoke-McpRequest -Session $chat.Session -Method 'initialize' -Params @{ clientInfo = @{ name = 'release_rehearsal'; title = 'Release rehearsal'; version = '1.0' } })
        Send-McpMessage -Session $chat.Session -Method 'initialized' -Notification
        $chat.Thread = [string](Invoke-McpRequest -Session $chat.Session -Method 'thread/start' -Params @{ cwd = $ChatDir }).result.thread.id
    }
    if ($chat.Session) { $chat.Process = $chat.Session.Process; $chat.App = $chat.Process; return $chat }
    [void]$chat.Process.Handle
    # Its window is there once two looks at it are the same; what it asks before that is answered with Enter.
    $before = ''
    for ($i = 0; $i -lt 40; $i++) {
        Start-Sleep -Seconds 2
        $text = Read-Console $chat "chat-$Name-start"
        if ($text -match $AppQuestions) { Note "$Name asks: $((($text -replace '\s+', ' ').Trim()))"; Send-Line $chat ''; $before = ''; continue }
        if ($text.Length -gt 40 -and $text -eq $before) { break }
        $before = $text
    }
    if (-not $chat.App -or $chat.App.HasExited) { Save-Picture "$Name-has-ended"; Note "$Name has ended$(if ($chat.App) { ", exit $($chat.App.ExitCode)" }); its window says: $(($text -replace '\s+', ' ').Trim())" }
    return $chat
}

# Asks a chat once, waits for its answer, and keeps what stands in its window then.
function Invoke-Question($Chat, [int] $Seconds = 100) {
    $Chat.Asked++
    $tag = "$($Chat.Name)-$($Chat.Asked)"
    $text = "Which mail accounts are there? [$tag]"
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    if ($Chat.Kind -eq 'editor') { $line = @{ type = 'user'; message = @{ role = 'user'; content = $text } } | ConvertTo-Json -Compress; Add-Content -LiteralPath $Chat.Session.Transcript -Value ">>> $line"; try { $Chat.Session.Stdin.WriteLine($line) } catch { Note "$tag cannot be asked: $($_.Exception.Message)" } }
    elseif ($Chat.Kind -eq 'codexapp') { [void](Send-McpRequest -Session $Chat.Session -Method 'turn/start' -Params @{ threadId = $Chat.Thread; input = @(@{ type = 'text'; text = $text }) }) }
    else { Send-Line $Chat $text }
    $looked = 0
    while ($clock.Elapsed.TotalSeconds -lt $Seconds -and @(Read-JsonLines $ChatLog | Where-Object { $_.tag -eq $tag -and $_.did -eq 'answers' }).Count -eq 0) {
        if (-not $Chat.App -or $Chat.App.HasExited) { break }
        if ($Chat.Session) { Read-ChatStream $Chat; continue }
        Start-Sleep -Milliseconds 500
        # Under the released version a person is asked whether the tool may be used, and says yes.
        if ($clock.Elapsed.TotalSeconds - $looked -gt 6) { $looked = $clock.Elapsed.TotalSeconds; if ((Read-Console $Chat "chat-$tag") -match $AppQuestions) { Save-Picture "$tag-asks"; Send-Line $Chat '' } }
    }
    $o = Get-Outcome @(Read-JsonLines $ChatLog) $tag ([int]$clock.Elapsed.TotalSeconds)
    if (-not $Chat.App) { $o.Text += '; the chat never started' } elseif ($Chat.App.HasExited) { $o.Text += "; the chat has ended, exit $($Chat.App.ExitCode)" }
    Start-Sleep -Seconds 2
    if ($Chat.Session) { Read-ChatStream $Chat } else { [void](Read-Console $Chat "chat-$tag"); Show-Chat $Chat; Save-Picture $tag }
    Note $o.Text
    return $o
}
function Show-Chat($Chat) {
    try { (New-Object -ComObject WScript.Shell).AppActivate($Chat.Process.Id) | Out-Null } catch { }
    Start-Sleep -Milliseconds 700
}
# Asked until it reads mail: a chat's first question can come before its mail server is there, whose first start after an
# update has taken 19 s here.
function Invoke-QuestionUntilOk($Chat, [int] $Most = 3, [int] $Pause = 0) {
    $tries = @()
    do { if ($tries.Count) { Start-Sleep -Seconds $Pause }; $o = Invoke-Question $Chat; $tries += $o.Text } while (-not $o.Ok -and $tries.Count -lt $Most)
    return [pscustomobject]@{ Ok = $o.Ok; Text = ($tries -join '; ') }
}
function Stop-Chats {
    foreach ($c in @($script:chats)) {
        if ($c.Session) { [System.IO.File]::WriteAllText((Join-Path $results "chat-$($c.Name)-errors.txt"), [string](Stop-McpStdioServer -Session $c.Session -WaitMilliseconds 8000 -KillIfStillRunning)) }
        else { foreach ($p in @($c.App, $c.Process)) { if ($p -and -not $p.HasExited) { $p.Kill(); [void]$p.WaitForExit(5000) } } }
    }
    $script:chats = @()
    if ($script:chatService -and -not $script:chatService.HasExited) { $script:chatService.Kill() }
}

# What a person does in a chat that has lost its mail server, from the least on, until it reads mail: what each step brought.
function Get-MailBack($Chat) {
    $steps = @()
    $did = ''
    $o = $null
    if ($Chat.Kind -eq 'terminal') {
        $did = '/mcp reconnect outlookai'
        Send-Line $Chat $did
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        # What is typed before that has ended is lost.
        $end = Wait-Until 90 { [regex]::Match((Read-Console $Chat 'chat-terminal-reconnected'), '(?i)(Reconnected to|Failed to reconnect|not found)[^\r\n]*').Value }
        Save-Picture 'terminal-reconnected'
        $steps += "$did, $([int]$clock.Elapsed.TotalSeconds) s: '$end'"
        $o = Invoke-Question $Chat
        $steps += $o.Text
    }
    if ($Chat.Kind -eq 'codex') {
        $did = '/new'
        Send-Line $Chat $did
        Start-Sleep -Seconds 6
        $o = Invoke-QuestionUntilOk $Chat
        $steps += "a new chat in the same window (/new): $($o.Text)"
        if (-not $o.Ok) {
            $again = Start-Chat 'codex' 'codexagain'
            $did = 'Codex started again'
            $o = Invoke-QuestionUntilOk $again
            $steps += "$did`: $($o.Text)"
        }
    }
    if ($Chat.Kind -eq 'codexapp') {
        $old = $Chat.Thread
        $did = 'a new chat in the running app'
        $Chat.Thread = [string](Invoke-McpRequest -Session $Chat.Session -Method 'thread/start' -Params @{ cwd = $ChatDir }).result.thread.id
        $o = Invoke-QuestionUntilOk $Chat
        $steps += "$did`: $($o.Text)"
        # And the chat that lost it, after its servers were read again, as the app's settings have it do.
        $Chat.Thread = $old
        $r = Invoke-McpRequest -Session $Chat.Session -Method 'config/mcpServer/reload'
        $x = Invoke-Question $Chat
        $steps += "the same chat, its servers read again ($(($r | ConvertTo-Json -Compress -Depth 5))): $($x.Text)"
    }
    return [pscustomobject]@{ Ok = [bool]($o -and $o.Ok); Did = $did; Text = ($steps -join '; ') }
}

function Get-MailServers { return @(Get-Process -Name 'OutlookAI.McpServer' -ErrorAction SilentlyContinue | ForEach-Object { try { [pscustomobject]@{ Id = $_.Id; Version = [string]$_.MainModule.FileVersionInfo.FileVersion; Started = $_.StartTime } } catch { } }) }
function Format-Servers($Servers) { return ((@($Servers | ForEach-Object { "$($_.Id) of $($_.Version) since $($_.Started.ToString('HH:mm:ss'))" })) -join ', ') }
function Get-RuntimeRequests { return @(Read-ServerLog | Where-Object { $_.host -eq 'builds.dotnet.microsoft.com' }).Count }
function Get-DownloadCount { return @(Read-ServerLog | Where-Object { $_.host -eq 'release-assets.githubusercontent.com' -and "$($_.status)" -eq '200' }).Count }
function Set-RuntimeAnswer([string] $Answer) { [System.IO.File]::WriteAllText($runtimeSwitch, $Answer) }

# An Outlook that a mail server started has no window to close; opened as a person opens it, it has.
function Clear-Outlook {
    if (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0) { return }
    if (Wait-Until 20 { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0 }) { return }
    if (-not (Get-ExplorerWindow)) { [void](Start-OutlookAsAPerson) }
    $c = Close-OutlookAsAPerson
    Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
}

# OutlookAI whole, of one version, nothing of a setup's left beside it and no setup at work.
function Add-WholeCheck([string] $What, [string] $Version) {
    [void](Wait-Until 20 { @(Get-SetupProcesses).Count -eq 0 })
    $s = Get-InstalledState
    $beside = @(Get-WhatIsBeside)
    $files = @(Get-SetupFiles '').Count
    $odd = @($s.files.Keys | Where-Object { $_ -notlike 'RegisterAI*' -and $s.files[$_] -ne $Version })
    Add-Check $What ($s.version -eq $Version -and $odd.Count -eq 0 -and $s.loadBehavior -eq 3 -and $beside.Count -eq 0 -and @(Get-SetupProcesses).Count -eq 0) "registered $($s.version), $files files, not of that version: $($odd -join ', '); LoadBehavior $($s.loadBehavior); beside them: $($beside -join ', '); setups at work: $(@(Get-SetupProcesses).Count)"
}

# =================================================================================================
# THE GROUND: elevated, after Prepare.
# =================================================================================================
function Invoke-PracticeGround {
    Assert-Elevated 'it registers a task that runs as administrator, and makes a user.'
    New-Item -ItemType Directory -Force -Path $ChatDir | Out-Null
    $built = Build-OpenChat $OpenChatExe
    Add-Check 'the stand-in for the two AI services is compiled' (Test-Path -LiteralPath $OpenChatExe) $built
    $url = @(Invoke-NativeCommand { & netsh.exe http add urlacl "url=http://localhost:$ChatPort/" 'sddl=D:(A;;GX;;;WD)' 2>&1 }) -join ' '
    Note "netsh: $url"
    if ($config.aiApps) {
        $claude = Join-Path $env:USERPROFILE '.claude.json'
        $codex = Join-Path $env:USERPROFILE '.codex\config.toml'
        $utf8 = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($claude, (Add-FirstDayToClaude ([System.IO.File]::ReadAllText($claude)) $ChatDir), $utf8)
        [System.IO.File]::WriteAllText($codex, (Add-StandInToCodex ([System.IO.File]::ReadAllText($codex)) $ChatDir), $utf8)
        $e = Get-AppEntries 'ground'
        Add-Check 'the two AI apps ask the stand-in, and what stood in their settings still does' $e.Others $e.Text
    }
    $line = "`$p = Start-Process -FilePath '$OutlookExe' -ArgumentList '/profile `"$($config.profile)`"' -PassThru; while (Test-Path -LiteralPath '$AdminOutlookFlag') { Start-Sleep -Milliseconds 250 }; foreach (`$p in @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { [void]`$p.CloseMainWindow() }"
    Register-ScheduledTask -TaskName $AdminOutlookTask -Force -Action (New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless powershell.exe -NoProfile -NonInteractive -EncodedCommand $([Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($line)))") `
        -Principal (New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Highest) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries) | Out-Null
    Add-Check 'an Outlook that runs as administrator can be started' ([bool](Get-ScheduledTask -TaskName $AdminOutlookTask -ErrorAction SilentlyContinue)) $AdminOutlookTask
    if (-not $config.otherUser) { return }

    # .NET 11 for the whole machine, which Prepare had moved away: back where Microsoft's own installer puts it.
    foreach ($d in @(Get-ChildItem -LiteralPath (Join-Path $state 'dotnet-aside') -Directory)) {
        foreach ($at in @('host\fxr', 'shared\Microsoft.NETCore.App', 'shared\Microsoft.WindowsDesktop.App', 'shared\Microsoft.AspNetCore.App')) {
            $prefix = $at.Replace('\', '-') + '-'
            if ($d.Name.StartsWith($prefix)) { Move-Item -LiteralPath $d.FullName -Destination (Join-Path $env:ProgramFiles "dotnet\$at\$($d.Name.Substring($prefix.Length))") }
        }
    }
    $machine = @(Get-ChildItem -LiteralPath (Join-Path $env:ProgramFiles 'dotnet\shared\Microsoft.NETCore.App') -Directory -Filter "$(([version]$config.runtimeVersion).Major).*" | ForEach-Object { $_.Name })
    Add-Check 'this PC has the mail server''s .NET for every user' ($machine.Count -gt 0) ($machine -join ', ')

    # The other user: a password nobody knows, in a file of this guest's alone, which the next restore takes away.
    $word = [Guid]::NewGuid().ToString('N') + 'Aa1!'
    [void](New-LocalUser -Name $OtherUserName -Password (ConvertTo-SecureString $word -AsPlainText -Force) -PasswordNeverExpires)
    Add-LocalGroupMember -SID 'S-1-5-32-545' -Member $OtherUserName
    [System.IO.File]::WriteAllText($OtherUserFile, $word)
    # Office's welcome is behind that user too. Its answers stand among the policies, which only an administrator writes, so
    # they are put into the user's own part of the registry before the first sign-in.
    Add-PracticeType
    $folder = [OaiPractice]::MakeProfile((Get-LocalUser -Name $OtherUserName).SID.Value, $OtherUserName)
    $said = @(Invoke-NativeCommand { & reg.exe load 'HKU\OaiOtherUser' (Join-Path $folder 'NTUSER.DAT') 2>&1 })
    $said += @(& (Join-Path $PSScriptRoot 'Set-OfficeFirstRunSuppressed.ps1') -ExpectedUser $env:USERNAME -Root 'Registry::HKEY_USERS\OaiOtherUser' -Execute 6>&1)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $said += @(Invoke-NativeCommand { & reg.exe unload 'HKU\OaiOtherUser' 2>&1 })
    Note ($said -join ' ')
    $rights = @(Invoke-NativeCommand { & icacls.exe $Dir /grant '*S-1-5-32-545:(OI)(CI)M' /T /Q 2>&1 }) -join ' '
    # The two AI apps where that user can reach them.
    if ($config.aiApps) { New-Item -ItemType Directory -Force -Path (Join-Path $Dir 'apps') | Out-Null; foreach ($f in @($ClaudeExe, $CodexExe)) { Copy-Item -LiteralPath $f -Destination (Join-Path $Dir 'apps') } }
    Start-Service -Name seclogon
    Add-Check 'there is a second Windows user' ([bool](Get-LocalUser -Name $OtherUserName -ErrorAction SilentlyContinue)) "$OtherUserName; $rights"
}

# =================================================================================================
# A CHAT THAT IS OPEN ACROSS AN UPDATE.
# =================================================================================================
function Invoke-ChatUpdate {
    $kinds = @('terminal', 'editor')
    # Only a 3.2 registers its mail server in Codex.
    if ((Get-AppEntries 'chats').Codex.command) { $kinds += @('codex', 'codexapp') }
    Start-ChatService
    try {
        $open = @()
        foreach ($k in $kinds) {
            $c = Start-Chat $k
            $o = Invoke-QuestionUntilOk $c
            Add-Check "$($c.Label): the chat reads mail, before the update" $o.Ok $o.Text
            # One that never did would say nothing about the update, and take minutes to say it.
            if ($o.Ok) { $open += $c }
        }
        $old = @(Get-MailServers)
        $asked = Get-RuntimeRequests
        Set-RuntimeAnswer 'served'
        Add-Check 'each of them has its own mail server, of the version that is installed' ($old.Count -ge $kinds.Count -and @($old | Where-Object { $_.Version -ne $config.releasedVersion }).Count -eq 0) (Format-Servers $old)

        # What the person does: closes Outlook, and leaves the chats as they are.
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends when its window is closed, the chats still open' $c.Closed "$($c.Seconds) s $($c.Left)"
        $ran = Watch-Update
        $script:facts.setupSeconds = $ran.Seconds
        Add-Check 'the update installs itself, nobody asked anything' ($ran.Started -and $ran.Ended -and @($ran.Windows | Where-Object { $_ -match '#32770' }).Count -eq 0) "started $($ran.Started) after $($ran.After) s, about $($ran.Seconds) s; its windows: $($ran.Windows -join ', ')"
        Test-AfterUpdate
        $s = Get-InstalledState
        Note "the runtime's requests: $asked before, $(Get-RuntimeRequests) now"
        Add-Check 'one runtime is in place, the one this version brings' ((@($s.privateRuntimes) -join ',') -eq $config.runtimeVersion) (@($s.privateRuntimes) -join ', ')
        $still = @(Get-MailServers | Where-Object { @($old | ForEach-Object { $_.Id }) -contains $_.Id })
        Add-Check 'none of the old mail servers is left' ($still.Count -eq 0) "still there: $(Format-Servers $still)"

        # What stands in the two terminals by itself, before anybody types; then each chat is asked, as a person goes on.
        foreach ($c in @($open | Where-Object { -not $_.Session })) { [void](Read-Console $c "chat-$($c.Name)-after-the-update"); Show-Chat $c; Save-Picture "$($c.Name)-after-the-update" }
        $script:facts.chats = [ordered]@{}
        foreach ($c in $open) {
            $first = Invoke-Question $c
            $script:facts.chats[$c.Name] = @($first.Text)
            # Claude Code in an editor starts a mail server that has ended at its next call; the others do not, and README.md
            # says what a person does there. Where that changed, the README has to.
            $goesOn = $c.Kind -eq 'editor'
            Add-Check "$($c.Label): the next question after the update $(if ($goesOn) { 'reads mail' } else { 'finds no mail server, as the README says' })" ($first.Ok -eq $goesOn) $first.Text
            if ($first.Ok) { continue }
            $back = Get-MailBack $c
            $script:facts.chats[$c.Name] += $back.Text
            Add-Check "$($c.Label): mail is back after what the README says" $back.Ok "$($back.Did); $($back.Text)"
        }
        $c = Start-Chat 'editor' 'new'
        $o = Invoke-QuestionUntilOk $c
        Add-Check 'a chat that is opened after the update reads mail' $o.Ok $o.Text
        $now = @(Get-MailServers)
        Add-Check 'the mail servers that answer now are the new version''s' ($now.Count -gt 0 -and @($now | Where-Object { $_.Version -ne $config.candidateVersion }).Count -eq 0) (Format-Servers $now)
    }
    finally { Stop-Chats }
    $gone = Wait-Until 30 { @(Get-MailServers).Count -eq 0 }
    Add-Check 'no mail server stays behind when the chats are closed' ([bool]$gone) (Format-Servers @(Get-MailServers))
    $startLog = Join-Path $env:LOCALAPPDATA 'OutlookAI\outlook-start.log'
    if (Test-Path -LiteralPath $startLog) { Copy-Item -LiteralPath $startLog -Destination $results }
    Clear-Outlook
}

# =================================================================================================
# THE UPDATE AFTER THIS ONE.
# =================================================================================================
function Invoke-NextReady {
    # The runtime an earlier version brought: this version's own is taken from under it, and cannot be had again yet.
    $own = Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet'
    Move-Item -LiteralPath $own -Destination (Join-Path $state 'dotnet-of-setup')
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $Dir $config.olderRuntimeFile), $own)
    Set-RuntimeAnswer 'refused'

    $o = Start-OutlookAsAPerson -AnswerTrust
    Add-Check "Outlook opens with $($config.releasedVersion)" ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
    $got = Wait-Until 180 { (Get-DownloadCount) -gt 0 }
    Start-Sleep -Seconds 10
    $mail = Open-NewMail
    $line = ''
    if ($mail) { $line = Get-VersionLine $mail; Move-PointerAway; Save-Picture 'next-update-ready'; Close-WithoutSaving $mail }
    Add-Check "it found and fetched $($config.candidateVersion), and its pane says that this waits for Outlook to close" ([bool]$got -and $line -match 'installs on close|close Outlook to install') "downloads $(Get-DownloadCount); '$line'"
    $h = Get-ServerHealth 'older-runtime'
    $s = Get-InstalledState
    Add-Check "the mail server runs on the older runtime $($config.olderRuntimeVersion)" ($h.Ok -and (@($s.privateRuntimes) -join ',') -eq $config.olderRuntimeVersion) "runtimes: $(@($s.privateRuntimes) -join ', '); $($h.Text)"
    [System.IO.File]::WriteAllLines((Join-Path $state 'settings-before.txt'), @(Get-SettingLines $AppKey))
}

function Invoke-KeptInstaller {
    $before = @(Get-ProgramLines)
    $fetched = Get-DownloadCount
    $held = [System.IO.File]::Open((Join-Path $SetupDir 'OutlookAI.vsto'), 'Open', 'Read', 'Read')
    try {
        $c = Close-OutlookAsAPerson
        $ran = Watch-Update
    }
    finally { $held.Dispose() }
    Add-Check 'an update that finds a file in use ends by itself, nobody asked anything' ($c.Closed -and $ran.Started -and $ran.Ended -and @($ran.Windows | Where-Object { $_ -match '#32770' }).Count -eq 0) "started $($ran.Started), about $($ran.Seconds) s; its windows: $($ran.Windows -join ', ')"
    Add-UntouchedCheck 'the version that was there is as it was, and the installer waits beside it' $before $config.releasedVersion -Refused
    $o = Start-OutlookAsAPerson
    Add-Check 'Outlook opens with that version and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
    # Its first look for an update is 30 s after its start.
    $polls = @(Read-ServerLog | Where-Object { $_.host -eq 'api.github.com' }).Count
    [void](Wait-Until 90 { @(Read-ServerLog | Where-Object { $_.host -eq 'api.github.com' }).Count -gt $polls })
    Start-Sleep -Seconds 15
    $mail = Open-NewMail
    $line = ''
    if ($mail) { $line = Get-VersionLine $mail; Move-PointerAway; Save-Picture 'kept-installer-ready'; Close-WithoutSaving $mail }
    Add-Check 'and has the update ready again without a second download' ($line -match 'installs on close|close Outlook to install' -and (Get-DownloadCount) -eq $fetched) "'$line'; downloads before $fetched, now $(Get-DownloadCount)"
}

# =================================================================================================
# SOMETHING STARTS WHILE SETUP COPIES.
# =================================================================================================
function Start-SilentUpdate { return Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -ArgumentList '/SILENT', '/SP-', '/NOCANCEL', '/NORESTART', '/NORESTARTAPPLICATIONS' -PassThru }

function Invoke-Meanwhile {
    $asked = Get-RuntimeRequests
    Start-ChatService
    try {
        $open = Start-Chat 'editor' 'open'
        $o = Invoke-QuestionUntilOk $open
        Add-Check 'a chat is open and reads mail' $o.Ok $o.Text
        Start-Sleep -Seconds 5
        Clear-Outlook

        # Setup held still in the moment OutlookAI's folder is empty, which takes it under a second.
        $s = Start-SetupUntilItWrites
        $setups = @(Get-SetupProcesses)
        foreach ($p in $setups) { [void][OaiRehearsalDesk]::NtSuspendProcess($p.Handle) }
        $there = Test-Path -LiteralPath $ServerExe
        try {
            $during = Invoke-Question $open 60
            $late = Start-Chat 'editor' 'late'
            $lateDuring = Invoke-Question $late 60
        }
        finally { foreach ($p in $setups) { [void][OaiRehearsalDesk]::NtResumeProcess($p.Handle) } }
        $ended = $s.Process.WaitForExit(240000)
        Add-Check 'setup is held while its folder is empty, and ends well once it goes on' ($s.Writes -and -not $there -and $ended -and $s.Process.ExitCode -eq 0) "the server's file was there: $there; ended $ended, exit $(if ($ended) { $s.Process.ExitCode })"
        Add-WholeCheck 'OutlookAI is whole after that' $config.candidateVersion
        Add-Check 'a question in that moment is answered, with a reason or that there are no mail tools' ($during.Answered -and -not $during.Ok) $during.Text
        # Claude Code does not try again after a start that failed, so both chats may stay without mail: a new one has it.
        $after = Invoke-Question $open
        Add-Check 'the chat that was asked in that moment is answered afterwards, with mail or with a reason' $after.Answered $after.Text
        $lateAfter = Invoke-Question $late
        Add-Check 'and so is the chat that was opened in that moment' $lateAfter.Answered "in that moment: $($lateDuring.Text); afterwards: $($lateAfter.Text)"
        $new = Start-Chat 'editor' 'fresh'
        $o = Invoke-QuestionUntilOk $new -Most 6 -Pause 8
        Add-Check 'a chat opened afterwards reads mail' $o.Ok $o.Text
    }
    finally { Stop-Chats }
    [void](Wait-Until 20 { @(Get-MailServers).Count -eq 0 })
    Clear-Outlook

    # An AI app that starts the mail server again and again while the update runs, as one that finds it gone does.
    $p = Start-SilentUpdate
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $starts = @()
    $noFile = 0
    while (-not $p.HasExited -and $clock.Elapsed.TotalSeconds -lt 300) {
        try { $starts += Start-McpStdioServer -ServerExe $ServerExe -TimeoutSeconds 20 -NoInitialize } catch { $noFile++ }
        [void]$p.WaitForExit(2000)
    }
    $ended = $p.HasExited
    $took = [int]$clock.Elapsed.TotalSeconds
    $ran = @($starts | Where-Object { -not $_.Process.HasExited }).Count
    foreach ($x in $starts) { [void](Stop-McpStdioServer -Session $x -WaitMilliseconds 3000 -KillIfStillRunning) }
    Add-Check 'an update ends well while an AI app starts the mail server every two seconds' ($ended -and $p.ExitCode -eq 0) "ended $ended, exit $(if ($ended) { $p.ExitCode }), $took s; $($starts.Count) start(s), $noFile found no server, $ran still ran at the end"
    Add-WholeCheck 'and OutlookAI is whole' $config.candidateVersion

    # The installer double-clicked twice.
    $first = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
    $page = Wait-Until 60 { @(Get-Windows | Where-Object { $_.Process -match $SetupProgram } | Where-Object { Find-Control $_ 'Install' }) | Select-Object -First 1 }
    $second = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
    $box = Wait-Until 60 { @(Get-Windows | Where-Object { $_.Process -match $SetupProgram -and $_.Class -eq '#32770' }) | Select-Object -First 1 }
    $said = ''
    if ($box) { $said = Get-Said $box }
    Save-Picture 'two-setups'
    Add-Check 'a second setup says that the first is running' ([bool]$page -and $said -match 'running|already') $said
    $installed = $false
    if ($page) { [OaiRehearsalDesk]::ClickOn((Find-Control $page 'Install')); Move-PointerAway; $installed = $first.WaitForExit(240000) }
    Add-Check 'the first goes on and ends well' ($installed -and $first.ExitCode -eq 0) "ended $installed, exit $(if ($installed) { $first.ExitCode })"
    $r = Invoke-SetupToItsEnd $second 'second-setup' @('OK')
    Add-Check 'and the second, told to go on after that, too' ($r.Ended -and $r.ExitCode -eq 0) $r.Text
    Add-WholeCheck 'OutlookAI is whole after both' $config.candidateVersion
    Add-Check 'none of this asked Microsoft for a runtime that is there already' ((Get-RuntimeRequests) -eq $asked) "requests before $asked, now $(Get-RuntimeRequests)"
}

# =================================================================================================
# SETUP AS A PERSON FOLLOWS IT, WHATEVER IT SAYS.
# =================================================================================================

function Add-PracticeType {
    if (([System.Management.Automation.PSTypeName]'OaiPractice').Type) { return }
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
public static class OaiPractice
{
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    public static void Press(IntPtr button) { PostMessage(button, 0x00F5, IntPtr.Zero, IntPtr.Zero); }

    // Windows and Outlook give room back by themselves, so whatever comes free is taken again until the file is let go.
    static Timer keeper;
    static readonly object gate = new object();
    public static void KeepFull(string ballast, long free)
    {
        var drive = new DriveInfo(ballast.Substring(0, 1));
        keeper = new Timer(delegate
        {
            lock (gate)
            {
                if (keeper == null) return;
                try
                {
                    long over = drive.AvailableFreeSpace - free;
                    if (over > 1 << 20) using (var f = new FileStream(ballast, FileMode.Open)) f.SetLength(f.Length + over);
                }
                catch (IOException) { }
            }
        }, null, 200, 200);
    }
    // A Windows user's folder and registry, as the first sign-in makes them.
    [DllImport("userenv.dll", CharSet = CharSet.Unicode)] static extern int CreateProfile(string sid, string name, System.Text.StringBuilder path, uint length);
    public static string MakeProfile(string sid, string name)
    {
        var path = new System.Text.StringBuilder(260);
        Marshal.ThrowExceptionForHR(CreateProfile(sid, name, path, 260));
        return path.ToString();
    }

    public static void LetGo() { lock (gate) { if (keeper != null) keeper.Dispose(); keeper = null; } }
}
'@
}

# What stands in a window: the texts of its controls, and of Windows' newer message, whose own text is in no control, what
# can be read on the screen.
function Get-Said($Window) {
    $text = (@(Get-Texts $Window) -join ' | ') -replace '\s+', ' '
    if (@([OaiRehearsalDesk]::Controls($Window.Handle) | Where-Object { [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($_) -eq 'DirectUIHWND' }).Count -gt 0) {
        Start-Sleep -Milliseconds 700
        $text += " | on the screen: $(Read-Screen ([OaiRehearsalDesk]::Box($Window.Handle)))"
    }
    return $text
}

# Setup from its first window to its end: on with every page, and each message answered with the first of -Choose it offers.
# What each said, and how setup ended. On a message that asks again (Retry, Try again) -WhenAsked first does, once, what a
# person does then; after -Most messages every further one is answered with Cancel.
function Invoke-SetupToItsEnd($Process, [string] $Label, [string[]] $Choose, [scriptblock] $WhenAsked, [int] $Most = 3, [int] $Seconds = 420) {
    Add-PracticeType
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $said = @()
    $messages = @()
    $clicks = @{}
    $did = $false
    while (-not $Process.HasExited -and $clock.Elapsed.TotalSeconds -lt $Seconds) {
        Start-Sleep -Milliseconds 900
        foreach ($w in @(Get-Windows | Where-Object { $_.Process -match $SetupProgram })) {
            $isMessage = $w.Class -eq '#32770'
            $buttons = @([OaiRehearsalDesk]::Controls($w.Handle) | Where-Object { [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($_) -match 'Button' })
            $names = @($buttons | ForEach-Object { [string][OaiRehearsalDesk]::TextOf($_) })
            # Setup's own window has a Cancel all the while it copies, so that one is only taken on a message.
            $wanted = @('Install', 'Next', 'Finish')
            if ($isMessage) { $wanted = $Choose + @('Retry|Try again', 'OK', 'Yes') }
            if ($isMessage -and $messages.Count -gt $Most) { $wanted = @('Cancel', 'Abort', 'No', 'OK') }
            $at = Select-Button $names $wanted
            if ($at -lt 0) { continue }
            $key = [string]$w.Handle
            $isNew = -not $clicks.ContainsKey($key)
            if ($isNew -or -not $isMessage) {
                $text = Get-Said $w
                if ($said -notcontains $text) { $said += $text; Save-Picture $Label; Note "setup says: $text" }
            }
            if ($isNew) {
                $clicks[$key] = 0
                if ($isMessage) {
                    $messages += $text
                    if ($WhenAsked -and -not $did -and $names[$at].Replace('&', '') -match '^(Retry|Try again)') { $did = $true; & $WhenAsked }
                }
            }
            # A window of Outlook's can stand over setup's own; then the button is pressed where the pointer cannot reach it.
            $clicks[$key]++
            if ($clicks[$key] -lt 3) { [OaiRehearsalDesk]::ClickOn($buttons[$at]) } else { [OaiPractice]::Press($buttons[$at]) }
            Move-PointerAway
        }
    }
    $ended = $Process.HasExited
    $code = $null
    if ($ended) { $code = $Process.ExitCode }
    return [pscustomobject]@{ Ended = $ended; ExitCode = $code; Said = $said; Messages = $messages; Helped = $did; Text = "ended $ended, exit $code, $([int]$clock.Elapsed.TotalSeconds) s; it said: $($said -join ' // ')" }
}

# =================================================================================================
# AN OUTLOOK THAT IS BUSY.
# =================================================================================================

# A mail with a subject and a line typed into it, never sent and never saved by this script.
function Open-TypedMail([string] $Subject, [string] $Line) {
    Start-Process -FilePath $OutlookExe -ArgumentList '/c', 'ipm.note', '/m', "`"practice@example.invalid?subject=$($Subject.Replace(' ', '%20'))`""
    $w = Wait-Until 90 { @(Get-Windows | Where-Object { $_.Class -eq 'rctrl_renwnd32' -and $_.Title.StartsWith($Subject) }) | Select-Object -First 1 }
    if (-not $w) { return $false }
    Start-Sleep -Seconds 4
    $b = [OaiRehearsalDesk]::Box($w.Handle)
    [OaiRehearsalDesk]::Click([int]($b[0] + ($b[2] - $b[0]) * 0.3), [int]($b[1] + ($b[3] - $b[1]) * 0.7))
    Start-Sleep -Milliseconds 500
    [System.Windows.Forms.SendKeys]::SendWait($Line)
    Start-Sleep -Seconds 1
    return $true
}
# What of those mails there is: in their windows, and in the Drafts folder Outlook itself keeps them in. Read only.
function Find-TypedMail([string] $Subject, [string] $Line) {
    $a = Connect-RunningOutlook
    if (-not $a.App) { return $a.Why }
    $where = @()
    foreach ($i in @($a.App.Inspectors)) { $m = $i.CurrentItem; if ([string]$m.Subject -ceq $Subject -and ([string]$m.Body).Contains($Line)) { $where += 'its window' } }
    foreach ($m in @($a.App.Session.GetDefaultFolder(16).Items)) { if ([string]$m.Subject -ceq $Subject -and ([string]$m.Body).Contains($Line)) { $where += 'Drafts' } }
    return ($where -join ' and ')
}
function Get-OutlookWindows { return (@(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' } | ForEach-Object { "$($_.Class) '$($_.Title)'$(if ($_.Class -eq '#32770') { " ($(Get-Said $_))" })" }) -join ', ') }

# One round: setup double-clicked over that Outlook, its proposal taken, and where it asks a person to close Outlook, that is
# done.
function Invoke-BusyRound([string] $What, [string] $Label, [scriptblock] $CloseByHand) {
    Save-Picture "$Label-before"
    $windows = Get-OutlookWindows
    $p = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
    $r = Invoke-SetupToItsEnd $p $Label @('Retry|Try again', 'OK') {
        Note "Outlook's windows when setup asks: $(Get-OutlookWindows)"
        & $CloseByHand
        [void](Wait-Until 60 { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0 })
    }
    $script:facts["round-$Label"] = [ordered]@{ windows = $windows; said = $r.Said; helped = $r.Helped }
    Add-Check "$What`: setup ends well, with what it asked for done" ($r.Ended -and $r.ExitCode -eq 0) "Outlook had $windows; it asked a person to close something: $($r.Helped); $($r.Text)"
    Add-Check "$What`: its page says that this Outlook goes on without it until it is opened again" (($r.Said -join ' ') -match 'Outlook is open\. Close it and open it again afterwards') "asked to close something: $($r.Helped)"
    Add-WholeCheck "$What`: OutlookAI is whole" $config.candidateVersion
    return $r
}
# Every window of Outlook's closed as a person closes them, what is open over the others first, mails without saving.
function Close-EveryOutlookWindow {
    for ($i = 0; $i -lt 8 -and @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -gt 0; $i++) {
        foreach ($w in @(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Title -and $_.Class -ne 'rctrl_renwnd32' })) { [OaiRehearsalDesk]::Close($w.Handle); Start-Sleep -Seconds 1 }
        $m = Get-ComposeWindow
        if ($m) { Close-WithoutSaving $m; continue }
        $e = Get-ExplorerWindow
        if ($e) { [OaiRehearsalDesk]::Close($e.Handle) }
        [void](Wait-Until 15 { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0 -or (Get-ExplorerWindow) })
    }
}
# After a round: an Outlook that setup left open goes on with OutlookAI in it; then it is closed, the installer its updater
# had waiting has nothing to do any more, and the next Outlook has the new version.
function Complete-BusyRound([string] $What) {
    foreach ($w in @(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Title -and $_.Class -ne 'rctrl_renwnd32' })) { [OaiRehearsalDesk]::Close($w.Handle); Start-Sleep -Seconds 1 }
    if (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -gt 0) {
        $mail = Open-NewMail
        $line = ''
        if ($mail) { $line = Get-VersionLine $mail; Move-PointerAway; Save-Picture 'the-outlook-that-stayed-open' }
        Add-Check "$What`: the Outlook that stayed open still has OutlookAI in it" ([bool]$line) "'$line'"
        Close-EveryOutlookWindow
    }
    Add-Check "$What`: Outlook ends" (Wait-Until 60 { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0 }) (Get-OutlookWindows)
    $again = Wait-Until 20 { @(Get-SetupProcesses).Count -gt 0 }
    if ($again) { [void](Wait-Until 240 { @(Get-SetupProcesses).Count -eq 0 }) }
    Add-Check "$What`: the updater does not install the same version once more" (-not $again) "a setup started: $([bool]$again)"
    $o = Start-OutlookAsAPerson -AnswerTrust
    $mail = $null
    if ($o.Window) { $mail = Open-NewMail }
    $line = ''
    if ($mail) { $line = Get-VersionLine $mail; Close-WithoutSaving $mail }
    Add-Check "$What`: the next Outlook has the new version" ($line -like "v$($config.candidateVersion)*") "$($o.Seconds) s; it asked: $($o.Asked -join ', '); '$line'"
}

function Invoke-BusyOutlook {
    # Two mails being written, and the updater's own setup waiting for this Outlook to close. Outlook makes the first letter
    # of a line a capital by itself.
    $what = 'Outlook with two mails being written'
    $line = 'Typed before the update'
    if (-not (Get-ExplorerWindow)) { [void](Start-OutlookAsAPerson -AnswerTrust) }
    $typed = @(foreach ($n in 1, 2) { Open-TypedMail "Practice mail $n" $line })
    $there = @(foreach ($n in 1, 2) { Find-TypedMail "Practice mail $n" $line })
    Add-Check 'two mails are being written' (@($typed | Where-Object { $_ }).Count -eq 2 -and @($there | Where-Object { $_ -match 'its window' }).Count -eq 2) ($there -join '; ')
    [void](Invoke-BusyRound $what 'busy-mails' { Close-EveryOutlookWindow })
    $kept = @(foreach ($n in 1, 2) { "mail $n`: $(Find-TypedMail "Practice mail $n" $line)" })
    Add-Check "$what`: what was typed is still there" (@($kept | Where-Object { $_ -match 'window|Drafts' }).Count -eq 2) ($kept -join '; ')
    Complete-BusyRound $what

    $what = 'OutlookAI Settings open'
    $s = Open-Settings
    if ($s) { [void](Select-SettingsPage $s 'Version and updates') }
    Add-Check "$what`: the window is there" ([bool]$s) (Get-OutlookWindows)
    [void](Invoke-BusyRound $what 'busy-settings' { Close-EveryOutlookWindow })
    Complete-BusyRound $what

    # Ctrl+Y is Outlook's "Go to Folder", which waits for an answer and lets nothing else in Outlook be done.
    $what = 'a window of Outlook''s own that waits for an answer'
    $w = Get-ExplorerWindow
    $b = [OaiRehearsalDesk]::Box($w.Handle)
    [OaiRehearsalDesk]::Click([int]($b[0] + ($b[2] - $b[0]) * 0.6), $b[1] + 20)
    [System.Windows.Forms.SendKeys]::SendWait('^y')
    $dialog = Wait-Until 15 { @(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Class -ne 'rctrl_renwnd32' -and $_.Title }) | Select-Object -First 1 }
    Add-Check "$what`: it is there" ([bool]$dialog) (Get-OutlookWindows)
    [void](Invoke-BusyRound $what 'busy-dialog' { Close-EveryOutlookWindow })
    Complete-BusyRound $what
    Close-EveryOutlookWindow

    $what = 'Outlook as administrator'
    [System.IO.File]::WriteAllText($AdminOutlookFlag, '')
    $task = @(Invoke-NativeCommand { & schtasks.exe /run /tn $AdminOutlookTask 2>&1 }) -join ' '
    $w = Wait-Until 120 { Get-ExplorerWindow }
    Start-Sleep -Seconds 10
    Add-Check "$what`: it is there" ([bool]$w) "$task $(Get-OutlookWindows)"
    # Windows lets no program that does not run as administrator close it, so the person does.
    [void](Invoke-BusyRound $what 'busy-administrator' { Remove-Item -LiteralPath $AdminOutlookFlag -ErrorAction SilentlyContinue })
    if (Test-Path -LiteralPath $AdminOutlookFlag) { Remove-Item -LiteralPath $AdminOutlookFlag }
    [void](Wait-Until 60 { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0 })
    Complete-BusyRound $what
    Close-EveryOutlookWindow
    Add-Check 'Outlook ends then too' (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0) (Get-OutlookWindows)
}

# =================================================================================================
# A FULL DISK.
# =================================================================================================

# A file that takes the disk but for -Bytes, made in a moment: nothing is written into it. It takes what comes free later too.
# What Windows says is free then is what setup reads. It is not where writing ends: on 2026-12-29 the updater's 49 MB went onto
# a disk with 20 MB free, and setup's 22 MB onto one with 1 MB. So the checks below take either end, and none in between.
function Set-FreeSpace([long] $Bytes) {
    Add-PracticeType
    [OaiPractice]::LetGo()
    if (Test-Path -LiteralPath $Ballast) { [System.IO.File]::Delete($Ballast) }
    if ($Bytes -lt 0) { return 'as it was' }
    $drive = New-Object System.IO.DriveInfo ($Ballast.Substring(0, 1))
    $f = [System.IO.File]::Create($Ballast)
    try { $f.SetLength($drive.AvailableFreeSpace - $Bytes) } finally { $f.Dispose() }
    [OaiPractice]::KeepFull($Ballast, $Bytes)
    Start-Sleep -Seconds 3
    return "$([math]::Round($drive.AvailableFreeSpace / 1MB)) MB free"
}
$NamesTheDisk = 'MB free|make room|disk space|space on the disk|disk is full|room for it on your disk'

function Invoke-FullDiskUpdate {
    $free = Set-FreeSpace 20MB
    try {
        $o = Start-OutlookAsAPerson -AnswerTrust
        Add-Check 'Outlook opens on a disk that is almost full' ($null -ne $o.Window) "$free; $($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $tried = Wait-Until 180 { @(Read-ServerLog | Where-Object { $_.host -eq 'release-assets.githubusercontent.com' }).Count -gt 0 }
        Start-Sleep -Seconds 12
        $mail = Open-NewMail
        $line = ''
        if ($mail) { $line = Get-VersionLine $mail; Move-PointerAway; Save-Picture 'update-on-a-full-disk'; Close-WithoutSaving $mail }
        $now = @(Read-ServerLog | Where-Object { $_.host -eq 'release-assets.githubusercontent.com' } | ForEach-Object { "$($_.status) $($_.bytes) bytes" })
        $came = $line -match 'installs on close|close Outlook to install'
        Add-Check 'the pane says that the update is ready, or that the disk has no room for it' ([bool]$tried -and ($came -or $line -match $NamesTheDisk)) "'$line'; the download: $($now -join '; ')"
        $c = Close-OutlookAsAPerson
        if (-not $came) { Start-Sleep -Seconds 5 }
        Add-Check 'Outlook ends, and nothing installs itself that did not come whole' ($c.Closed -and ($came -or @(Get-SetupProcesses).Count -eq 0)) "$($c.Seconds) s $($c.Left)"
    }
    finally { [void](Set-FreeSpace -1) }
    if ($came) {
        [void](Wait-Until 60 { @(Get-SetupProcesses).Count -gt 0 })
        [void](Wait-Until 240 { @(Get-SetupProcesses).Count -eq 0 })
        Add-WholeCheck 'the update that came is whole' $config.candidateVersion
        return
    }
    Add-WholeCheck 'the version that was there is whole' $config.releasedVersion
    $left = @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Name) $($_.Length)" })
    Add-Check 'half a download does not stay behind' ($left.Count -eq 0) ($left -join ', ')
    $before = Get-DownloadCount
    $o = Start-OutlookAsAPerson
    [void](Wait-Until 180 { (Get-DownloadCount) -gt $before })
    Start-Sleep -Seconds 10
    $mail = Open-NewMail
    $line = ''
    if ($mail) { $line = Get-VersionLine $mail; Move-PointerAway; Close-WithoutSaving $mail }
    Add-Check 'with room on the disk the next start of Outlook has the update ready' ($line -match 'installs on close|close Outlook to install') "'$line'"
}

function Stop-Setups { Get-SetupProcesses | ForEach-Object { try { $_.Kill() } catch { } } }

function Invoke-FullDisk {
    # By hand, with less room than setup wants: the person makes room when it asks, and clicks Retry.
    $free = Set-FreeSpace 40MB
    try {
        $p = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
        $r = Invoke-SetupToItsEnd $p 'full-disk-by-hand' @('Retry|Try again', 'OK') { [void](Set-FreeSpace -1) }
    }
    finally { [void](Set-FreeSpace -1) }
    if (-not $r.Ended) { Stop-Setups }
    Add-Check 'setup by hand says that the disk has too little room, and goes on once there is' ($r.Ended -and $r.ExitCode -eq 0 -and $r.Helped -and ($r.Messages -join ' ') -match $NamesTheDisk) "$free; $($r.Text)"
    Add-WholeCheck 'and OutlookAI is whole' $config.candidateVersion
    $before = @(Get-ProgramLines)

    # The same as the updater starts it, with nobody at the PC.
    $free = Set-FreeSpace 40MB
    try {
        $p = Start-SilentUpdate
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $box = Wait-Until 90 { if ($p.HasExited) { 'ended' } else { @(Get-Windows | Where-Object { $_.Process -match $SetupProgram -and $_.Class -eq '#32770' }) | Select-Object -First 1 } }
        $said = ''
        $refused = ''
        if ($box -and $box -isnot [string]) {
            $said = Get-Said $box
            Save-Picture 'full-disk-by-itself'
            $server = $null
            try {
                $server = Start-McpStdioServer -ServerExe $ServerExe -TimeoutSeconds 60
                $refused = ([string]@((Invoke-McpToolCall -Session $server -Tool 'list_accounts').result.content)[0].text) -replace '\s+', ' '
            }
            catch { $refused = $_.Exception.Message }
            finally { if ($server) { [void](Stop-McpStdioServer -Session $server -WaitMilliseconds 5000 -KillIfStillRunning) } }
        }
        Add-Check 'an update by itself on a full disk ends by itself, or says that it will' (($p.HasExited -and $p.ExitCode -ne 0) -or ($said -match 'ends by itself' -and $said -match $NamesTheDisk)) "$free; ended $($p.HasExited) after $([int]$clock.Elapsed.TotalSeconds) s; it said: $said; a mail call meanwhile: $refused"
        if (-not $p.HasExited) { $r = Invoke-SetupToItsEnd $p 'full-disk-by-itself-cancelled' @('Cancel', 'Yes', 'OK'); Note $r.Text }
        if (-not $p.HasExited) { Stop-Setups }
    }
    finally { [void](Set-FreeSpace -1) }
    $kept = @(Get-WhatIsBeside)
    Add-UntouchedCheck 'and the version that was there is as it was' $before $config.candidateVersion -Refused:($kept -contains $SetupCopy)

    # A disk that has room when setup starts and is full a moment later, with the version before already set aside.
    $s = Start-SetupUntilItWrites
    $setups = @(Get-SetupProcesses)
    foreach ($x in $setups) { [void][OaiRehearsalDesk]::NtSuspendProcess($x.Handle) }
    try { $free = Set-FreeSpace 1MB } finally { foreach ($x in $setups) { [void][OaiRehearsalDesk]::NtResumeProcess($x.Handle) } }
    try { $r = Invoke-SetupToItsEnd $s.Process 'full-disk-half-way' @('Cancel', 'Yes', 'OK') } finally { [void](Set-FreeSpace -1) }
    if (-not $r.Ended) { Stop-Setups }
    $came = $r.Ended -and $r.ExitCode -eq 0
    Add-Check 'a disk that fills up while setup copies: setup ends well, or says so and ends when it is cancelled' ($s.Writes -and $r.Ended -and ($came -or ($r.Messages -join ' ') -match $NamesTheDisk)) "$free; $($r.Text)"
    if ($came) { Add-WholeCheck 'and nothing is half installed' $config.candidateVersion; $before = @(Get-ProgramLines) }
    else { Add-UntouchedCheck 'and nothing is half installed: the version that was there is back' $before $config.candidateVersion -Refused:($kept -contains $SetupCopy) }

    # No room at all.
    $free = Set-FreeSpace 1MB
    try {
        $p = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
        $r = Invoke-SetupToItsEnd $p 'no-room-at-all' @('OK', 'Cancel', 'Yes') -Seconds 120
    }
    finally { [void](Set-FreeSpace -1) }
    if (-not $r.Ended) { Stop-Setups }
    Add-Check 'with no room at all setup says so' ($r.Ended -and ($r.Said -join ' ') -match $NamesTheDisk) "$free; $($r.Text)"
    Add-UntouchedCheck 'and the version that was there is as it was' $before $config.candidateVersion -Refused:($kept -contains $SetupCopy)

    # Room for OutlookAI, and none for the runtime, which has to be fetched.
    $own = Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet'
    Move-Item -LiteralPath $own -Destination (Join-Path $state 'dotnet-aside-full')
    $free = Set-FreeSpace 85MB
    try {
        $p = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
        $r = Invoke-SetupToItsEnd $p 'no-room-for-the-runtime' @('OK')
    }
    finally { [void](Set-FreeSpace -1) }
    $log = Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet-setup.log'
    $why = ''
    if (Test-Path -LiteralPath $log) { Copy-Item -LiteralPath $log -Destination (Join-Path $results 'dotnet-setup-full-disk.log'); $why = (@([System.IO.File]::ReadAllLines($log) | Select-Object -Last 3) -join ' | ') }
    Add-Check 'setup says that the disk has no room for the runtime' ($r.Ended -and $r.ExitCode -eq 0 -and ($r.Messages -join ' ') -match $NamesTheDisk) "$free; $($r.Text); the runtime's log: $why"
    $folders = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OutlookAI') -Directory -Filter 'dotnet*' | ForEach-Object { $_.Name })
    Add-Check 'no half of a runtime stays' ($folders.Count -eq 0) ($folders -join ', ')
    Add-WholeCheck 'OutlookAI itself is whole' $config.candidateVersion
    $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'room-again'
    Add-Check 'with room on the disk the installer, run again, brings the runtime' ($ran.Ok -and @((Get-InstalledState).privateRuntimes) -contains $config.runtimeVersion) "$($ran.Text); runtimes: $(@((Get-InstalledState).privateRuntimes) -join ', ')"
}

# =================================================================================================
# ANOTHER PC: .NET 11 FOR EVERY USER, AND A USER FOLDER WITH AN APOSTROPHE.
# =================================================================================================
function Invoke-MachineRuntime {
    $asked = Get-RuntimeRequests
    $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
    Add-Check 'setup ends by itself, and says nothing of a runtime' ($ran.Ok -and $ran.Windows.Count -eq 1) $ran.Text
    # It brings its own runtime all the same, as README.md says, here from the package that stands beside the installer.
    $s = Get-InstalledState
    Add-Check 'it brings the mail server''s own runtime all the same' ((Get-RuntimeRequests) -eq $asked -and (@($s.privateRuntimes) -join ',') -eq $config.runtimeVersion) "requests: $((Get-RuntimeRequests) - $asked); its own: $(@($s.privateRuntimes) -join ', ')"
    $o = Start-OutlookAsAPerson -AnswerTrust
    Add-Check 'Outlook opens with it' ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
    $h = Get-ServerHealth 'own-runtime'
    Add-Check 'the mail server runs' $h.Ok $h.Text
    Move-Item -LiteralPath (Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet') -Destination (Join-Path $state 'dotnet-aside-machine')
    $h = Get-ServerHealth 'machine-runtime'
    Add-Check 'and without that runtime on the PC''s own .NET' $h.Ok $h.Text
    $c = Close-OutlookAsAPerson
    Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
    $p = Start-Uninstall 'machine-runtime'
    [void]$p.WaitForExit(300000)
    [void](Wait-Until 120 { @(Get-UninstallProcesses).Count -eq 0 })
    $dotnet = @(Get-ChildItem -LiteralPath (Join-Path $env:ProgramFiles 'dotnet\shared\Microsoft.NETCore.App') -Directory | ForEach-Object { $_.Name })
    Add-Check 'an uninstall leaves the PC''s own .NET alone' (-not (Get-InstalledState).version -and @($dotnet | Where-Object { $_ -like "$(([version]$config.runtimeVersion).Major).*" }).Count -gt 0) ($dotnet -join ', ')
}

# The phase OtherUserRun as the other user, on this same desktop, and its checks as this phase's own.
function Invoke-OtherUser {
    Set-RuntimeAnswer 'served'
    $word = ConvertTo-SecureString ([System.IO.File]::ReadAllText($OtherUserFile)) -AsPlainText -Force
    $line = "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'Measure-ReleaseRehearsal.ps1')`" -Phase OtherUserRun -Dir `"$Dir`" -Execute -ExpectedUser `"$OtherUserName`""
    # Not Start-Process: with nothing said of variables Windows makes that user's own, and this script goes by them.
    $start = New-Object System.Diagnostics.ProcessStartInfo "$PSHOME\powershell.exe", $line
    $start.UseShellExecute = $false
    $start.Domain = $env:COMPUTERNAME
    $start.UserName = $OtherUserName
    $start.Password = $word
    $start.LoadUserProfile = $true
    $start.WorkingDirectory = $Dir
    $p = [System.Diagnostics.Process]::Start($start)
    $ended = $p.WaitForExit(1200000)
    if (-not $ended) { Save-Picture 'other-user-hangs' }
    $record = Join-Path $results 'OtherUserRun.json'
    if (-not (Test-Path -LiteralPath $record)) { Add-Check 'the other user''s run wrote its record' $false "ended $ended"; return }
    foreach ($c in @(([System.IO.File]::ReadAllText($record) | ConvertFrom-Json).checks)) { Add-Check "as $OtherUserName`: $($c.what)" ([bool]$c.ok) $c.seen }
    if (-not $ended) { Add-Check 'the other user''s run ended' $false 'still running after 20 minutes' }
}

function Invoke-OtherUserRun {
    Add-Check 'this user''s folder has an apostrophe in its name' ($env:USERPROFILE.Contains("'") -and $SetupDir.StartsWith($env:USERPROFILE)) "$env:USERPROFILE; $SetupDir"
    if ($config.aiApps) {
        New-Item -ItemType Directory -Force -Path $AppsDir | Out-Null
        foreach ($f in @('claude.exe', 'codex.exe')) { Copy-Item -LiteralPath (Join-Path $Dir "apps\$f") -Destination $AppsDir }
        $said = @(Invoke-NativeCommand { & $ClaudeExe mcp add --scope user other -- $OtherServer 2>&1 }) + @(Invoke-NativeCommand { & $CodexExe mcp add other -- $OtherServer 2>&1 })
        Note ($said -join ' ')
        $claude = Join-Path $env:USERPROFILE '.claude.json'
        [System.IO.File]::WriteAllText($claude, (Add-FirstDayToClaude ([System.IO.File]::ReadAllText($claude)) $ChatDir), (New-Object System.Text.UTF8Encoding($false)))
    }
    $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'other-user-setup'
    Add-Check 'setup, double-clicked, ends by itself and names this user' ($ran.Ok -and $ran.Said.Contains("Windows user $env:USERNAME.")) "$($ran.Text); $($ran.Said)"
    Add-WholeCheck 'OutlookAI is whole in that folder' $config.candidateVersion
    if ($config.aiApps) {
        $e = Get-AppEntries 'other-user'
        Add-Check 'both AI apps have the mail server by its path in that folder' ($e.Claude.command -eq $ServerExe -and $e.Claude.rule -and $e.Codex.command -eq $ServerExe -and $e.Codex.approval -eq 'approve') $e.Text
        # Claude Code starts every server it has for this, in a folder it trusts, and says of each whether it connected.
        Push-Location $ChatDir
        try { $list = @(Invoke-NativeCommand { & $ClaudeExe mcp list 2>&1 }) -join ' | ' } finally { Pop-Location }
        Add-Check 'Claude Code starts it from there' ($list -match 'outlookai: [^|]*Connected') $list
        $list = @(Invoke-NativeCommand { & $CodexExe mcp get outlookai 2>&1 }) -join ' | '
        Add-Check 'Codex reads its path back as it is' $list.Contains($ServerExe) $list
    }
    $server = $null
    try {
        $server = Start-McpStdioServer -ServerExe $ServerExe -TimeoutSeconds 60
        $tools = @((Invoke-McpRequest -Session $server -Method 'tools/list').result.tools).Count
        $p = Start-SilentUpdate
        $ended = $p.WaitForExit(240000)
        Add-Check 'the mail server runs there, and an update stops it and ends well' ($tools -gt 10 -and $ended -and $p.ExitCode -eq 0 -and $server.Process.HasExited) "$tools tools; ended $ended, exit $(if ($ended) { $p.ExitCode }); the server ended: $($server.Process.HasExited)"
    }
    catch { Add-Check 'the mail server runs there, and an update stops it and ends well' $false $_.Exception.Message }
    finally { if ($server) { [void](Stop-McpStdioServer -Session $server -WaitMilliseconds 3000 -KillIfStillRunning) } }
    Add-WholeCheck 'OutlookAI is whole after that update' $config.candidateVersion

    # Outlook for this user, with a data file of its own and no account.
    Start-Process -FilePath $OutlookExe -ArgumentList '/PIM', 'practice'
    $asked = @()
    $loaded = Wait-Until 240 {
        $q = Find-Window $TrustPromptTitle
        if ($q) { $script:trusted = $true; $b = Find-Control $q 'Install'; if ($b) { [OaiRehearsalDesk]::ClickOn($b) } }
        $null -ne (Get-AddInStart)
    }
    Start-Sleep -Seconds 10
    Save-Picture 'other-user-outlook'
    Add-Check 'Outlook loads OutlookAI from there' ([bool]$loaded -and (Get-InstalledState).loadBehavior -eq 3) "it asked about the publisher: $([bool]$script:trusted); LoadBehavior $((Get-InstalledState).loadBehavior); windows: $(Get-OutlookWindows)"
    $s = Open-Settings
    Add-Check 'and OutlookAI Settings opens' ([bool]$s) (Get-OutlookWindows)
    if ($s) { Save-Picture 'other-user-settings'; [OaiRehearsalDesk]::Close($s.Handle) }
    Close-EveryOutlookWindow
    [void](Wait-Until 60 { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -eq 0 })
    $p = Start-Uninstall 'other-user'
    [void]$p.WaitForExit(300000)
    [void](Wait-Until 120 { @(Get-UninstallProcesses).Count -eq 0 })
    $e = Get-AppEntries 'other-user-uninstalled'
    Add-Check 'an uninstall takes it out of that folder and of both AI apps' (-not (Get-InstalledState).version -and -not (Test-Path -LiteralPath $SetupDir) -and $e.Claude.command -eq '' -and $e.Codex.command -eq '') "$($e.Text); left: $(@(Get-SetupFiles '') -join ', ')"
}

# What Measure-ReleaseRehearsal.ps1 calls on the desktop: the phase, when it is one of these.
function Invoke-PracticePhase {
    switch ($Phase) {
        'ChatUpdate' { Invoke-ChatUpdate }
        'NextReady' { Invoke-NextReady }
        'KeptInstaller' { Invoke-KeptInstaller }
        'Meanwhile' { Invoke-Meanwhile }
        'FullDiskUpdate' { Invoke-FullDiskUpdate }
        'BusyOutlook' { Invoke-BusyOutlook }
        'FullDisk' { Invoke-FullDisk }
        'MachineRuntime' { Invoke-MachineRuntime }
        'OtherUser' { Invoke-OtherUser }
        'OtherUserRun' { Invoke-OtherUserRun }
    }
}
