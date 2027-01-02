# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Measure-ReleaseRehearsal.ps1 and of RehearsalPractice.ps1. The first loads it for its -SelfTest and runs
    it. Not run on its own.

.DESCRIPTION
    It calls the two scripts' own functions with made-up input. It compiles OpenChat.cs, the stand-in for the AI services, and
    asks it questions, and it types into a console window that it starts itself, hidden. It needs no guest and no Outlook.
#>

# That a step which fails is a failed check, also where its phase goes on. The two functions stand where only a guest comes,
# so they are taken out of the script's text. What they call is made up here.
function Test-FailedStep([string] $ScriptPath) {
    $said = New-Object System.Collections.Generic.List[string]
    function Add-Check([string] $What, [bool] $Ok, [string] $Seen) { $said.Add("$Ok $What") }
    function Start-Process { }
    function Save-Picture { }
    function Remove-Item { }
    function Wait-Until { return $null }
    # ps51-native-stderr-ok: dot-sources one function of the script, no program
    . (Get-ScriptFunction $ScriptPath 'Open-NewMail')
    # ps51-native-stderr-ok: dot-sources one function of the script, no program
    . (Get-ScriptFunction $ScriptPath 'Stop-AdminServer')
    $mail = Open-NewMail
    Assert-SelfTestEqual 'a new mail that does not open is a failed check' 'False a new mail opens' "$mail$($said -join ', ')"
    $said.Clear()
    Stop-AdminServer
    Assert-SelfTestEqual 'and so is a mail server of an administrator that runs on' 'False the mail server that ran as administrator has ended' ($said -join ', ')
}

# What RehearsalPractice.ps1 decides, and OpenChat itself, compiled and asked as the two apps ask it, with a console window
# of its own to read and to type into.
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

# The self-test, and the end of the script: the exit code is 0 when every check held. $ScriptPath is the script it tests.
function Invoke-SelfTest([string] $ScriptPath) {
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
    Assert-SelfTestEqual 'or refused, where the run is about that' 503 (Get-Answer 'builds.dotnet.microsoft.com' '/dotnet/r.zip' '' $etag $c 'refused').Status
    Assert-SelfTestTrue 'or stops half-way' (Get-Answer 'builds.dotnet.microsoft.com' '/dotnet/r.zip' '' $etag $c 'stalls').Stalls
    Assert-SelfTestTrue 'and then only the runtime' (-not (Get-Answer $to.Host $to.AbsolutePath '' $etag $c 'stalls').Stalls)
    Assert-SelfTestEqual 'anything else is 404' 404 (Get-Answer 'github.com' '/a/b/other' '' $etag $c).Status
    Assert-SelfTestEqual 'and so is one host''s path on another' 404 (Get-Answer 'github.com' '/dotnet/r.zip' '' $etag $c).Status

    $d = Compare-Lines @('k\a = 1', 'k\b = x = y') @('k\b = x = y', 'k\a = 1', 'k\c = 3')
    Assert-SelfTestTrue 'nothing lost when every value is still there, an equals sign in one too' (@($d.Lost).Count -eq 0 -and $d.New -contains 'k\c')
    $d = Compare-Lines @('k\OutlookAI\Mcp\Status = 1', 'k\OutlookAI\Mcp\StatusBox = 1') @()
    Assert-SelfTestEqual 'what the released version noted for itself may go, and nothing else' 'k\OutlookAI\Mcp\StatusBox is gone' (@($d.Lost | Where-Object { $_ -notmatch $OldNotes }) -join '; ')
    $d = Compare-Lines @('k\a = 1', 'k\b = 2') @('k\a = 0')
    Assert-SelfTestTrue 'a changed value and one that is gone are both lost' (@($d.Lost).Count -eq 2)
    Assert-SelfTestTrue 'the version line is known by its version' ((Test-VersionLine 'v3.2.0.7 - checked 1m ago' '3.2.0.7') -and (Test-VersionLine 'v3.2.0.7' '3.2.0.7'))
    Assert-SelfTestTrue 'and another version''s is not' (-not (Test-VersionLine 'v3.2.0.71 - checked' '3.2.0.7') -and -not (Test-VersionLine 'v3.1.0.325' '3.2.0.7'))
    $texts = Get-TypeSource (Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.Core.AddIn\ClaudeStream.cs')
    $begins = @(@('NotInstalled\(string path\)\s*\{\s*return "([^"\\]+)', 'NotSignedIn =\s*"([^"\\]+)') | ForEach-Object { [regex]::Match($texts, $_).Groups[1].Value })
    Assert-SelfTestEqual 'the pane''s two errors of a rehearsal are known by the words the product has for them, and not taken for each other' 'True False False True' "$($begins[0] -match $NoClaudeCode) $($begins[0] -match $NotSignedIn) $($begins[1] -match $NoClaudeCode) $($begins[1] -match $NotSignedIn)"
    Test-FailedStep $ScriptPath
    $error5 = "Claude Code is not authenticated.`n`nThen sign in with your Claude subscription in the browser and try again."
    Assert-SelfTestTrue 'an error read to its last words is whole' (Test-ErrorIsWhole $error5 'Claude Code is not authenticated. Then sign in with your Claude subscription in the browser and try again')
    Assert-SelfTestTrue 'and one that ends in dots is not' (-not (Test-ErrorIsWhole $error5 'Claude Code is not authenticated. Then sign in with your Claude subscription in th...'))
    $j = '{"mcpServers":{"outlookai":{"command":"C:\\x\\s.exe"},"other":{"command":"C:\\Tools\\other-server.exe"}}}'
    $e = Get-ClaudeEntry $j '{"permissions":{"allow":["Bash(git status)","mcp__outlookai__*"]}}'
    Assert-SelfTestTrue 'Claude Code''s entry, its rule and what is somebody else''s are read' ($e.command -eq 'C:\x\s.exe' -and $e.rule -and $e.otherServer -and $e.otherRule)
    $e = Get-ClaudeEntry '{"numStartups":1}' ''
    Assert-SelfTestTrue 'and that there is none' ($e.command -eq '' -and -not $e.rule -and -not $e.otherServer)
    $e = Get-CodexEntry "[mcp_servers.other]`ncommand = 'C:\Tools\other-server.exe'`n[mcp_servers.outlookai]`ncommand = `"C:\\x\\s.exe`"`ndefault_tools_approval_mode = `"approve`"`n[mcp_servers.outlookai.tools.send]`ncommand = `"no`"`n"
    Assert-SelfTestTrue 'Codex''s too' ($e.command -eq 'C:\x\s.exe' -and $e.approval -eq 'approve' -and $e.otherServer)
    Assert-SelfTestEqual 'and that there is none' '' (Get-CodexEntry "model = `"x`"`n").command
    Test-Practice
    exit (Complete-SelfTest)
}
