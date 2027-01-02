# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Starts an MCP server and talks to it over its standard input and output: send a request and read its reply, call
    a tool, stop the server. Dot-sourced; it runs nothing.

.DESCRIPTION
    JSON-RPC 2.0, one message per line, in UTF-8 without a byte order mark. A reply is matched to its request by id,
    and every other line is skipped. The self-test of Set-SignatureSettings.ps1 tests these functions, also against a
    stand-in for the server.

    The server logs to its standard error, which is read in the background from the start: a pipe that nobody reads
    fills up and stops the server in the middle of a reply. A read of the standard output that still waits when a
    reply's time is over is kept for the next read. So no line is lost, and there are never two reads at once, which
    .NET refuses.

    A session is a hashtable: Process; Stdin; Stderr, the read of the standard error; Transcript, a file that gets
    every line sent (">>> ") and read ("<<< "), or $null; TimeoutSeconds for each reply; NextId; PendingRead, the read
    that still waits, or $null; and LastReplyLine, the last reply as the server wrote it. A caller may add keys of
    its own.
#>

# The line that a request or a notification is sent as.
function ConvertTo-McpMessage {
    param([string] $Method, $Params, $Id, [switch] $Notification)
    $message = [ordered]@{ jsonrpc = '2.0'; method = $Method }
    if (-not $Notification) { $message['id'] = $Id }
    if ($null -ne $Params) { $message['params'] = $Params }
    return ($message | ConvertTo-Json -Depth 20 -Compress)
}

# The reply, when a line answers request $Id with a result or an error. $null for every other line: another request's
# reply, a notification, a blank line, or text that is not JSON.
function Get-McpReplyFor {
    param([string] $Line, $Id)
    if ([string]::IsNullOrWhiteSpace($Line)) { return $null }
    $parsed = $null
    try { $parsed = $Line | ConvertFrom-Json } catch { return $null }
    if ($null -eq $parsed) { return $null }
    $names = @($parsed.PSObject.Properties.Name)
    if (-not ($names -contains 'id')) { return $null }
    if ("$($parsed.id)" -ne "$Id") { return $null }
    if (-not (($names -contains 'result') -or ($names -contains 'error'))) { return $null }
    return $parsed
}

# A tool's answer, read from its text. Throws with the server's words on a JSON-RPC error and on a tool that refused,
# which has isError or an 'error' in its answer.
function Get-McpToolResult {
    param($Reply, [string] $Tool)
    if ($Reply.PSObject.Properties.Name -contains 'error') { throw "$Tool failed: $($Reply.error | ConvertTo-Json -Depth 10 -Compress)" }
    $text = [string]@($Reply.result.content)[0].text
    $answer = $null
    try { $answer = $text | ConvertFrom-Json } catch { throw "$Tool answered with text that is not JSON: $text" }
    $refused = ($Reply.result.PSObject.Properties.Name -contains 'isError') -and ($Reply.result.isError -eq $true)
    if ($refused -or ($null -ne $answer -and ($answer.PSObject.Properties.Name -contains 'error'))) { throw "$Tool refused: $text" }
    return $answer
}

# Starts the server and initializes the session. With -NoInitialize it only starts it, for a caller that initializes
# the session itself or speaks another protocol. -ArgumentList is the server's command line. A server that cannot be
# initialized is stopped, and the error that is thrown carries what it wrote to standard error.
function Start-McpStdioServer {
    param(
        [Parameter(Mandatory = $true)] [string] $ServerExe,
        [string] $ArgumentList,
        [string] $ClientName = 'outlookai-guest',
        [int] $TimeoutSeconds = 300,
        [string] $Transcript,
        [switch] $NoInitialize
    )
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $ServerExe
    if ($ArgumentList) { $psi.Arguments = $ArgumentList }
    $psi.WorkingDirectory = Split-Path $ServerExe -Parent
    $psi.RedirectStandardInput = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.StandardOutputEncoding = New-Object Text.UTF8Encoding($false)
    $psi.StandardErrorEncoding = New-Object Text.UTF8Encoding($false)
    # In a console set to UTF-8, Windows PowerShell's .NET writes a byte order mark before the first line, and the
    # server then cannot read that line.
    if ([Console]::InputEncoding.GetPreamble().Length -gt 0) { [Console]::InputEncoding = New-Object Text.UTF8Encoding($false) }
    $process = [Diagnostics.Process]::Start($psi)
    $stdin = New-Object IO.StreamWriter($process.StandardInput.BaseStream, (New-Object Text.UTF8Encoding($false)))
    $stdin.AutoFlush = $true
    $session = @{
        Process = $process; Stdin = $stdin; Stderr = $process.StandardError.ReadToEndAsync(); Transcript = $Transcript
        TimeoutSeconds = $TimeoutSeconds; NextId = 1; PendingRead = $null; LastReplyLine = $null
    }
    if ($NoInitialize) { return $session }
    try {
        [void](Invoke-McpRequest -Session $session -Method 'initialize' -Params @{ protocolVersion = '2025-06-18'; capabilities = @{}; clientInfo = @{ name = $ClientName; version = '1.0' } })
        Send-McpMessage -Session $session -Method 'notifications/initialized' -Notification
    }
    catch {
        $failure = $_.Exception.Message
        $stderr = Stop-McpStdioServer -Session $session
        if ($stderr) { $failure = "$failure`nthe server's standard error:`n$($stderr.TrimEnd())" }
        throw $failure
    }
    return $session
}

function Send-McpMessage {
    param([hashtable] $Session, [string] $Method, $Params, $Id, [switch] $Notification)
    $json = ConvertTo-McpMessage -Method $Method -Params $Params -Id $Id -Notification:$Notification
    if ($Session.Transcript) { Add-Content -Path $Session.Transcript -Value ">>> $json" }
    $Session.Stdin.WriteLine($json)
}

# Sends a request and returns its id, the session's next one unless -Id gives it. Read-McpReply reads the reply.
function Send-McpRequest {
    param([hashtable] $Session, [string] $Method, $Params, $Id)
    if ($null -eq $Id) {
        $Id = $Session.NextId
        $Session.NextId = $Session.NextId + 1
    }
    Send-McpMessage -Session $Session -Method $Method -Params $Params -Id $Id
    return $Id
}

# The reply to request $Id, within the session's time or -TimeoutSeconds. Throws when the server ends or the time is
# over; with -NullWhenNone it returns $null then. A read that still waits is kept in PendingRead for the next call.
function Read-McpReply {
    param([hashtable] $Session, $Id, [int] $TimeoutSeconds = 0, [switch] $NullWhenNone)
    $process = $Session.Process
    $seconds = $Session.TimeoutSeconds
    if ($TimeoutSeconds -gt 0) { $seconds = $TimeoutSeconds }
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    $why = "no answer to request $Id within $seconds s"
    while ($waited.Elapsed.TotalSeconds -lt $seconds) {
        if ($null -eq $Session.PendingRead) {
            if ($process.HasExited -and $process.StandardOutput.EndOfStream) { $why = "the server exited $($process.ExitCode) before answering request $Id"; break }
            $Session.PendingRead = $process.StandardOutput.ReadLineAsync()
        }
        $remaining = [int]([Math]::Max(1000, $seconds * 1000 - $waited.Elapsed.TotalMilliseconds))
        if (-not $Session.PendingRead.Wait($remaining)) { break }
        $line = $Session.PendingRead.Result
        $Session.PendingRead = $null
        if ($null -eq $line) { $why = "the server closed its output before answering request $Id"; break }
        if ($line.Trim() -eq '') { continue }
        if ($Session.Transcript) { Add-Content -Path $Session.Transcript -Value "<<< $line" }
        $reply = Get-McpReplyFor -Line $line -Id $Id
        if ($null -ne $reply) {
            $Session.LastReplyLine = $line
            return $reply
        }
    }
    if ($NullWhenNone) { return $null }
    throw $why
}

# One request and its reply. Without -Id the session numbers it.
function Invoke-McpRequest {
    param([hashtable] $Session, [string] $Method, $Params, $Id)
    $Id = Send-McpRequest -Session $Session -Method $Method -Params $Params -Id $Id
    return (Read-McpReply -Session $Session -Id $Id)
}

# The 'call' value of a still_running answer, which the server gives for a call that takes longer than 45 s. $null for
# any other reply.
function Get-McpStillRunningCall {
    param($Reply)
    if (-not ($Reply.PSObject.Properties.Name -contains 'result')) { return $null }
    $text = [string]@($Reply.result.content)[0].text
    if (-not $text.StartsWith('{"status":"still_running"')) { return $null }
    return [string]($text | ConvertFrom-Json).call
}

# One tool call and the reply with its own result. After a still_running answer it asks with wait_for_result, as that
# answer says.
function Invoke-McpToolCall {
    param([hashtable] $Session, [string] $Tool, $Arguments = @{}, $Id)
    $reply = Invoke-McpRequest -Session $Session -Method 'tools/call' -Params @{ name = $Tool; arguments = $Arguments } -Id $Id
    while ($null -ne ($call = Get-McpStillRunningCall $reply)) {
        $reply = Invoke-McpRequest -Session $Session -Method 'tools/call' -Params @{ name = 'wait_for_result'; arguments = @{ call = $call } }
    }
    return $reply
}

# One tool call and its answer, parsed.
function Invoke-McpTool {
    param([hashtable] $Session, [string] $Tool, [hashtable] $Arguments = @{}, $Id)
    $reply = Invoke-McpToolCall -Session $Session -Tool $Tool -Arguments $Arguments -Id $Id
    return (Get-McpToolResult -Reply $reply -Tool $Tool)
}

# A client ends a session by closing the server's input, and the server then exits by itself.
function Close-McpStdioInput {
    param([hashtable] $Session)
    if ($null -ne $Session -and $null -ne $Session.Stdin) { try { $Session.Stdin.Dispose() } catch { } }
}

# Closes the input and gives the server -WaitMilliseconds to exit. It is not killed, because it owns a COM host that is
# attached to Outlook; -KillIfStillRunning does kill it after that time. Returns what the server wrote to standard
# error, or ''. Once the server has exited it waits up to 5 s for the end of that.
function Stop-McpStdioServer {
    param([hashtable] $Session, [int] $WaitMilliseconds = 30000, [switch] $KillIfStillRunning)
    if ($null -eq $Session) { return '' }
    Close-McpStdioInput -Session $Session
    $process = $Session.Process
    if ($null -ne $process -and -not $process.HasExited) {
        if (-not $process.WaitForExit($WaitMilliseconds) -and $KillIfStillRunning) {
            try { $process.Kill() } catch { }
            [void]$process.WaitForExit(5000)
        }
    }
    $stderr = ''
    if ($null -ne $Session.Stderr) {
        if ($null -ne $process -and $process.HasExited -and -not $Session.Stderr.IsCompleted) { [void]$Session.Stderr.Wait(5000) }
        if ($Session.Stderr.IsCompleted) { try { $stderr = [string]$Session.Stderr.Result } catch { } }
    }
    return $stderr
}
