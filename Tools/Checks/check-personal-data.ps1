# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Fails when personal data has reached the repository: a name, address or machine detail of the
    maintainer or of anybody else that has to stay out of this public repository.

.DESCRIPTION
    What it finds:
      1. Known identifiers, from the private list only. The values, each with the placeholder to write
         instead, live in one place: the maintainer's checkout, .work\personal-data\identifiers.json,
         which git ignores. Nothing about them is committed - no value, and no hash of one, because a
         hash of a short word is found again by hashing a dictionary. The list is read where the check
         runs: in the git hooks and in a release, from the checkout, or from the main checkout an
         agent's worktree belongs to; on the build VM, from the copy
         Testbed/host/Invoke-TestsOnBuildVm.ps1 puts into each run of a VM that has no network and is
         reverted after every run.
         A word is a run of letters and digits, compared in lower case. So an address matches whatever
         punctuation joins its words, and a match never starts or ends inside a longer word
         ("majority" holds no name). An identifier may be allowed in named files: the maintainer's
         name in LICENSE.
      2. Generic shapes, which need no list: an e-mail address outside the reserved domains (RFC 2606
         and RFC 6761); a Windows profile path or a Claude project folder with a real-looking user
         name; a private key block; a key or certificate file (.pfx, .p12, .snk, .pem, .key); a
         Windows default computer name (DESKTOP-, LAPTOP-, WIN- and its random suffix).
      3. The names of the machine it runs on: its user name, its computer name and its account SID,
         except a testbed VM's (OAI-*) and that VM's own account.
      4. A .gitignore that does not cover the key and certificate files.
    1 to 3 are looked for in a file's text, in its name and in a commit message.

    Without the private list it cannot check the known identifiers, and says so instead of passing:
    the tree check exits 3 (not checked), the -SelfTest prints NOT CHECKED beside its real-tree pass
    and the build-VM runner's summary names the missing list, and a hook still checks the generic
    shapes and this machine's names and says what it left out.

    The baseline, personal-data.json, says per file and per rule how many findings the tree may still
    hold: more fails, fewer is reported so that the number can come down. The hooks need no baseline:
    they fail a commit that adds an occurrence to a file, and only that.

    Modes:
      (default)            Every tracked file - git ls-files, or every file on disk under -RepoRoot
                           but build output where there is no git, as on the build VM. The release
                           runs it as a guard (Tools/Publish-Release.ps1), in both shells.
      -Hook pre-commit     What `git diff --cached` adds, per file.
      -Hook commit-msg F   The commit message in file F, up to git's scissors line.
      -Hook pre-push R U   Every commit the push sends to remote R that R does not have yet: its
                           message and what it adds, per file. Git's ref lines arrive on stdin.
      -SelfTest            Synthetic cases for every rule, then the commit's own files against the
                           private list and the baseline. Runs on the build VM.

    It prints no value. A finding names the file or the message, up to eight of its lines, the
    identifier's id and kind; a generic finding shows its value masked, and a file whose own name holds
    a value is named with stars in its place. Keep it that way: its output can end up in a log or a
    commit message.

    What it cannot see: a value glued into a longer word ("xyzSmith"); a name the list does not hold; a
    fact about a mailbox that is no name at all (an item count); and binary files, those with a NUL
    byte in their first 8 KB, except that a key or certificate file is found by its name.

    Exit codes: 0 clean; 1 personal data found; 3 not checked - no private list, nothing could be read,
    or git failed; 4 refused - a list that holds no identifier, or a row without one, or an unusable
    argument.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script; in a hook, to the working tree git
    runs the hook in.

.PARAMETER ListPath
    The committed baseline. Defaults to personal-data.json beside this script.

.PARAMETER IdentifiersFile
    The private list. Defaults to .work\personal-data\identifiers.json under -RepoRoot, then under the
    main checkout of the repository -RepoRoot belongs to (an agent's worktree finds the maintainer's).

.PARAMETER IncludeWorkingTree
    Also check untracked files git does not ignore - worth passing before a commit.

.PARAMETER ReportPath
    Also write every finding, those the baseline allows included, as JSON to this file: per file and
    rule, the count and the lines. It holds no value.

.PARAMETER Hook
    Run as the named git hook. Tools/Install-GitHooks.ps1 installs the hooks that pass it.

.PARAMETER HookArguments
    What git passes the hook: the message file for commit-msg, the remote's name and URL for
    pre-push.

.PARAMETER SelfTest
    Synthetic cases, then this commit's own files against the private list. Build VM only.

.EXAMPLE
    pwsh -File Tools/Checks/check-personal-data.ps1
    powershell -NoProfile -File Tools/Checks/check-personal-data.ps1 -IncludeWorkingTree
#>
[CmdletBinding(DefaultParameterSetName = 'Tree', PositionalBinding = $false)]
param(
    [string] $RepoRoot,
    [string] $ListPath,
    [string] $IdentifiersFile,
    [Parameter(ParameterSetName = 'Tree')] [switch] $IncludeWorkingTree,
    [Parameter(ParameterSetName = 'Tree')] [string] $ReportPath,
    [Parameter(Mandatory = $true, ParameterSetName = 'Hook')] [ValidateSet('pre-commit', 'commit-msg', 'pre-push')] [string] $Hook,
    [Parameter(ParameterSetName = 'Hook', ValueFromRemainingArguments = $true)] [string[]] $HookArguments = @(),
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)
# Here, not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while param() defaults are
# evaluated under -File.
if (-not $PSBoundParameters.ContainsKey('ListPath')) { $ListPath = Join-Path $PSScriptRoot 'personal-data.json' }

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# ---------------------------------------------------------------------------------------------
# Constants.
# ---------------------------------------------------------------------------------------------

# Hashed in front of every value and every word the matcher looks up. No hash is kept or committed, so
# the salt only has to be the same on both sides of one run.
$Salt = 'OutlookAI personal data v1|'

# Where the private list lives, relative to a checkout.
$PrivateListRelative = '.work\personal-data\identifiers.json'

# Reserved for documentation and testing (RFC 2606, RFC 6761): any address under them is fine.
$ReservedEmailDomains = @('example.com', 'example.net', 'example.org')
$ReservedTopLevelDomains = @('example', 'invalid', 'test', 'localhost')
# Real addresses that are public on purpose: git's own SSH user at GitHub, and the address agents'
# Co-Authored-By lines carry.
$AllowedEmailAddresses = @('git@github.com', 'noreply@anthropic.com')
$AllowedEmailDomainSuffixes = @('users.noreply.github.com')
# A last label that is a file's extension, not a top-level domain: x@example.com.ost is a file.
$FileExtensionLabels = @('ost', 'pst', 'nst', 'vsto', 'xml', 'json', 'txt', 'log', 'md', 'cs', 'ps1', 'dll', 'exe', 'msg', 'eml', 'zip', 'png')

# User names in a profile path that name nobody: placeholders, Windows' own profiles, the testbed
# VMs' account, and the stand-ins tests use. Any other name of three or more letters fails, so a test
# writes <user> or one of these.
$PlaceholderUserNames = @(
    'public', 'default', 'default user', 'all users', 'administrator', 'vmadmin',
    'me', 'you', 'user', 'username', 'someone', 'somebody', 'tester', 'test', 'testuser', 'example',
    'alice', 'bob', 'carol', 'dave', 'eve', 'mallory', 'trent'
)
# The testbed VMs' computer names (Testbed/testbed.json), which are no secret.
$TestbedComputerNamePrefix = 'OAI-'

# Key and certificate files: never tracked, and .gitignore must say so.
$KeyFileExtensions = @('.pfx', '.p12', '.snk', '.pem', '.key')
$KeyFileIgnoreRules = @('*.pfx', '*.p12', '*.snk', '*.pem', '*.key')

# A file is text unless it has a NUL byte in its first 8 KB (git's own test), or one of these.
$BinaryExtensions = @('.png', '.jpg', '.jpeg', '.gif', '.ico', '.bmp', '.exe', '.dll', '.pdb', '.zip', '.7z', '.msi', '.cab', '.nupkg', '.snk', '.pfx', '.p12', '.der', '.cer')

# Directories a walk without git never enters: build output and scratch.
$WalkSkipDirectories = @('.git', 'bin', 'obj', '.vs', '.work', 'TestResults', 'node_modules', 'packages')

# The generic shapes, as .NET regular expressions.
$EmailPattern = '(?<![A-Za-z0-9._%+-])[A-Za-z0-9][A-Za-z0-9._%+-]*@(?<domain>[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,24})(?![A-Za-z0-9-])'
# A profile folder: Users, then the user's segment - doubled separators included, as JSON, C# and
# regex escaping write them. Whatever comes before (a drive, a variable, file:///) does not matter.
$UserPathPattern = '(?i)[\\/]+(?:Users|Documents and Settings)[\\/]+(?<user>[^\\/\s"''<>|:*?`,;)\]}]+)(?<after>[\\/]?)'
# Claude Code's project folders encode a path, C:\Users\<user>\x as C--Users-<user>-x.
$ClaudeSlugPattern = '(?i)(?<![A-Za-z0-9])[A-Z]--Users-(?<user>[A-Za-z0-9._]+?)(?:-|$|(?=[\\/"''\s]))'
$PrivateKeyPattern = '-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----'
$DefaultComputerNamePattern = '(?<![A-Za-z0-9-])(?:DESKTOP-[A-Z0-9]{7}|LAPTOP-[A-Z0-9]{7}|WIN-[A-Z0-9]{11})(?![A-Za-z0-9-])'

# Compiled for a whole tree, interpreted for a hook's few lines, where compiling would be most of the wait.
$RegexOptions = [System.Text.RegularExpressions.RegexOptions]::None
if ($PSCmdlet.ParameterSetName -eq 'Tree' -or $PSCmdlet.ParameterSetName -eq 'SelfTest') { $RegexOptions = [System.Text.RegularExpressions.RegexOptions]::Compiled }
$EmailRegex = New-Object System.Text.RegularExpressions.Regex($EmailPattern, $RegexOptions)
$UserPathRegex = New-Object System.Text.RegularExpressions.Regex($UserPathPattern, $RegexOptions)
$ClaudeSlugRegex = New-Object System.Text.RegularExpressions.Regex($ClaudeSlugPattern, $RegexOptions)
$PrivateKeyRegex = New-Object System.Text.RegularExpressions.Regex($PrivateKeyPattern, $RegexOptions)
$DefaultComputerNameRegex = New-Object System.Text.RegularExpressions.Regex($DefaultComputerNamePattern, $RegexOptions)

# Each shape runs only on a text that holds what it must contain: most files hold none of these, and a
# regular expression tried at every position of the whole tree takes most of the check's time.
function Test-Holds([string] $Text, [string[]] $Needles) {
    foreach ($n in $Needles) { if ($Text.IndexOf($n, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }
    return $false
}

$ExitClean = 0
$ExitFound = 1
$ExitNotChecked = 3
$ExitRefused = 4

# ---------------------------------------------------------------------------------------------
# The matcher. C# for speed: a whole tree is about two million word runs to look up. Windows PowerShell
# 5.1's Add-Type compiles it with the .NET Framework's own compiler, so it is C# 5: no interpolation, no =>.
# ---------------------------------------------------------------------------------------------
$MatcherSource = @'
using System;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;

namespace OutlookAIPersonalData
{
    public sealed class WordSpan
    {
        public int Start;
        public int Length;
        public string Lower;
    }

    public sealed class IdentifierHit
    {
        public int Entry;
        public int Start;
        public int Length;
        public int Line;
        public int Column;
    }

    public static class TextShape
    {
        // Runs of letters and digits, lower-cased: what an identifier is compared word by word.
        public static List<WordSpan> Words(string text)
        {
            List<WordSpan> words = new List<WordSpan>();
            if (string.IsNullOrEmpty(text)) { return words; }
            int i = 0;
            int n = text.Length;
            while (i < n)
            {
                if (char.IsLetterOrDigit(text[i]))
                {
                    int start = i;
                    while (i < n && char.IsLetterOrDigit(text[i])) { i++; }
                    WordSpan w = new WordSpan();
                    w.Start = start;
                    w.Length = i - start;
                    w.Lower = text.Substring(start, i - start).ToLowerInvariant();
                    words.Add(w);
                }
                else { i++; }
            }
            return words;
        }

        public static string Normalize(string value)
        {
            List<WordSpan> words = Words(value);
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < words.Count; i++)
            {
                if (i > 0) { sb.Append(' '); }
                sb.Append(words[i].Lower);
            }
            return sb.ToString();
        }

        public static int WordCount(string value)
        {
            return Words(value).Count;
        }

        public static int[] LineStarts(string text)
        {
            List<int> starts = new List<int>();
            starts.Add(0);
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] == '\n') { starts.Add(i + 1); }
            }
            return starts.ToArray();
        }

        // The 1-based line and column of an offset.
        public static int[] Position(int[] lineStarts, int offset)
        {
            int lo = 0;
            int hi = lineStarts.Length - 1;
            while (lo < hi)
            {
                int mid = (lo + hi + 1) / 2;
                if (lineStarts[mid] <= offset) { lo = mid; } else { hi = mid - 1; }
            }
            return new int[] { lo + 1, offset - lineStarts[lo] + 1 };
        }

        public static string HashHex(string salt, string normalized)
        {
            using (SHA256 sha = SHA256.Create())
            {
                byte[] h = sha.ComputeHash(Encoding.UTF8.GetBytes(salt + normalized));
                StringBuilder sb = new StringBuilder(64);
                for (int i = 0; i < h.Length; i++) { sb.Append(h[i].ToString("x2")); }
                return sb.ToString();
            }
        }
    }

    public sealed class Matcher
    {
        private sealed class WordState
        {
            public int Entry = -1;          // a one-word identifier this word is
            public List<int> Starts;        // the several-word identifiers this word begins
        }

        private readonly byte[] saltBytes;
        private readonly SHA256 sha;
        private readonly List<byte[]> full = new List<byte[]>();
        private readonly int[] wordCounts;
        private readonly Dictionary<string, int> single = new Dictionary<string, int>(StringComparer.Ordinal);
        private readonly Dictionary<string, List<int>> firsts = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        private readonly Dictionary<string, WordState> seen = new Dictionary<string, WordState>(StringComparer.Ordinal);
        private byte[] buffer;

        // fullHashes[i]: the identifier's hash; firstHashes[i]: its first word's, or empty for one
        // word; wordCounts[i]: how many words it has.
        public Matcher(string salt, string[] fullHashes, string[] firstHashes, int[] wordCounts)
        {
            this.saltBytes = Encoding.UTF8.GetBytes(salt);
            this.sha = SHA256.Create();
            this.buffer = new byte[saltBytes.Length + 1024];
            Buffer.BlockCopy(saltBytes, 0, buffer, 0, saltBytes.Length);
            this.wordCounts = wordCounts;
            for (int i = 0; i < fullHashes.Length; i++)
            {
                string h = fullHashes[i].ToLowerInvariant();
                full.Add(FromHex(h));
                if (wordCounts[i] <= 1) { single[h] = i; continue; }
                string f = firstHashes[i];
                if (f == null || f.Length != 64) { throw new ArgumentException("an identifier of several words needs its first word's hash"); }
                f = f.ToLowerInvariant();
                List<int> list;
                if (!firsts.TryGetValue(f, out list)) { list = new List<int>(); firsts[f] = list; }
                list.Add(i);
            }
        }

        private static byte[] FromHex(string hex)
        {
            if (hex == null || hex.Length != 64) { throw new ArgumentException("a SHA-256 is 64 hex digits"); }
            byte[] b = new byte[32];
            for (int i = 0; i < 32; i++) { b[i] = Convert.ToByte(hex.Substring(i * 2, 2), 16); }
            return b;
        }

        private byte[] Hash(string normalized)
        {
            int max = saltBytes.Length + Encoding.UTF8.GetMaxByteCount(normalized.Length);
            if (buffer.Length < max)
            {
                byte[] grown = new byte[max * 2];
                Buffer.BlockCopy(saltBytes, 0, grown, 0, saltBytes.Length);
                buffer = grown;
            }
            int len = Encoding.UTF8.GetBytes(normalized, 0, normalized.Length, buffer, saltBytes.Length);
            return sha.ComputeHash(buffer, 0, saltBytes.Length + len);
        }

        private static string Hex(byte[] h)
        {
            StringBuilder sb = new StringBuilder(64);
            for (int i = 0; i < h.Length; i++) { sb.Append(h[i].ToString("x2")); }
            return sb.ToString();
        }

        private static bool Same(byte[] a, byte[] b)
        {
            for (int j = 0; j < 32; j++) { if (a[j] != b[j]) { return false; } }
            return true;
        }

        // What one word is: hashed once per distinct word, however often it occurs.
        private WordState State(string word)
        {
            WordState s;
            if (seen.TryGetValue(word, out s)) { return s; }
            s = new WordState();
            string h = Hex(Hash(word));
            int e;
            if (single.TryGetValue(h, out e)) { s.Entry = e; }
            List<int> list;
            if (firsts.TryGetValue(h, out list)) { s.Starts = list; }
            if (seen.Count < 1000000) { seen[word] = s; }
            return s;
        }

        private IdentifierHit NewHit(int entry, List<WordSpan> words, int first, int last, ref int[] lineStarts, string text)
        {
            if (lineStarts == null) { lineStarts = TextShape.LineStarts(text); }
            IdentifierHit hit = new IdentifierHit();
            hit.Entry = entry;
            hit.Start = words[first].Start;
            hit.Length = words[last].Start + words[last].Length - words[first].Start;
            int[] pos = TextShape.Position(lineStarts, hit.Start);
            hit.Line = pos[0];
            hit.Column = pos[1];
            return hit;
        }

        // Every listed identifier in a text: the entry, the span, the line and the column.
        public List<IdentifierHit> Find(string text)
        {
            List<IdentifierHit> hits = new List<IdentifierHit>();
            if (full.Count == 0 || string.IsNullOrEmpty(text)) { return hits; }
            List<WordSpan> words = TextShape.Words(text);
            int[] lineStarts = null;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < words.Count; i++)
            {
                WordState s = State(words[i].Lower);
                if (s.Entry >= 0) { hits.Add(NewHit(s.Entry, words, i, i, ref lineStarts, text)); }
                if (s.Starts == null) { continue; }
                foreach (int entry in s.Starts)
                {
                    int n = wordCounts[entry];
                    if (i + n > words.Count) { continue; }
                    sb.Length = 0;
                    for (int k = 0; k < n; k++)
                    {
                        if (k > 0) { sb.Append(' '); }
                        sb.Append(words[i + k].Lower);
                    }
                    if (Same(Hash(sb.ToString()), full[entry])) { hits.Add(NewHit(entry, words, i, i + n - 1, ref lineStarts, text)); }
                }
            }
            return hits;
        }
    }
}
'@

function Initialize-Matcher {
    if (-not ('OutlookAIPersonalData.Matcher' -as [type])) {
        Add-Type -TypeDefinition $MatcherSource
    }
}

# ---------------------------------------------------------------------------------------------
# Pure helpers: no file, no git. -SelfTest checks them.
# ---------------------------------------------------------------------------------------------

function ConvertTo-NormalizedIdentifier([string] $Value) {
    Initialize-Matcher
    return [OutlookAIPersonalData.TextShape]::Normalize($Value)
}

function Get-IdentifierHash([string] $Value) {
    Initialize-Matcher
    return [OutlookAIPersonalData.TextShape]::HashHex($Salt, (ConvertTo-NormalizedIdentifier $Value))
}

# The hash of a value's first word: what an identifier of several words is found by.
function Get-FirstWordHash([string] $Value) {
    $normalized = ConvertTo-NormalizedIdentifier $Value
    $first = @($normalized.Split(' '))[0]
    return [OutlookAIPersonalData.TextShape]::HashHex($Salt, $first)
}

# A value shown in a finding: its first character and its shape, never the rest.
function Get-MaskedValue([string] $Value) {
    if ([string]::IsNullOrEmpty($Value)) { return '' }
    $at = $Value.IndexOf('@')
    if ($at -gt 0) {
        $domain = $Value.Substring($at + 1)
        $dot = $domain.LastIndexOf('.')
        $tld = ''
        if ($dot -ge 0) { $tld = $domain.Substring($dot) }
        $domainHead = ''
        if ($domain.Length -gt 0) { $domainHead = $domain.Substring(0, 1) }
        return $Value.Substring(0, 1) + '***@' + $domainHead + '***' + $tld
    }
    return $Value.Substring(0, 1) + '***'
}

function Test-ReservedEmailDomain([string] $Domain) {
    $d = $Domain.ToLowerInvariant()
    $labels = @($d.Split('.'))
    # x@example.com.ost is a file named after an address: judge the address.
    if ($labels.Count -gt 2 -and ($FileExtensionLabels -contains $labels[$labels.Count - 1])) {
        $d = ($labels[0..($labels.Count - 2)]) -join '.'
        $labels = @($d.Split('.'))
    }
    foreach ($r in $ReservedEmailDomains) {
        if ($d -eq $r -or $d.EndsWith('.' + $r)) { return $true }
    }
    return ($ReservedTopLevelDomains -contains $labels[$labels.Count - 1])
}

function Test-AllowedEmail([string] $Address, [string] $Domain) {
    if (Test-ReservedEmailDomain $Domain) { return $true }
    if ($AllowedEmailAddresses -contains $Address.ToLowerInvariant()) { return $true }
    foreach ($s in $AllowedEmailDomainSuffixes) {
        $d = $Domain.ToLowerInvariant()
        if ($d -eq $s -or $d.EndsWith('.' + $s)) { return $true }
    }
    return $false
}

# A user segment of a profile path that names nobody.
function Test-PlaceholderUserName([string] $Name, [bool] $LastSegment) {
    $n = $Name.Trim()
    if ($n.Length -le 2) { return $true }
    if ($n -match '^[<%$\{\*\.\[]') { return $true }
    if ($PlaceholderUserNames -contains $n.ToLowerInvariant()) { return $true }
    # C:\Users\x.vsto: a file directly under Users, not a user.
    if ($LastSegment -and $n -match '\.[A-Za-z0-9]{1,6}$') { return $true }
    return $false
}

function Test-KeyFilePath([string] $Path) {
    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    return ($KeyFileExtensions -contains $ext)
}

# Identifier entries a list contributes. Each: Id, Kind, Hash, First (its first word's hash, for
# several words), Words, AllowedIn (paths), Source.
function New-IdentifierEntry([string] $Id, [string] $Kind, [string] $Hash, [string] $First, [int] $Words, [string[]] $AllowedIn, [string] $Source) {
    $f = ''
    if ($First) { $f = $First.ToLowerInvariant() }
    return [pscustomobject]@{
        Id        = $Id
        Kind      = $Kind
        Hash      = $Hash.ToLowerInvariant()
        First     = $f
        Words     = [Math]::Max(1, $Words)
        AllowedIn = @($AllowedIn | Where-Object { $_ } | ForEach-Object { $_.Replace('\', '/') })
        Source    = $Source
    }
}

# An entry from a value: the private list's, the machine's, and the self-test's.
function New-EntryFromValue([string] $Id, [string] $Kind, [string] $Value, [string[]] $AllowedIn, [string] $Source) {
    Initialize-Matcher
    $words = [OutlookAIPersonalData.TextShape]::WordCount($Value)
    $first = ''
    if ($words -gt 1) { $first = Get-FirstWordHash $Value }
    return New-IdentifierEntry $Id $Kind (Get-IdentifierHash $Value) $first $words $AllowedIn $Source
}

# The names of the machine that runs the check, as identifiers - unless they are the testbed's.
function Get-MachineEntries([string] $UserName, [string] $ComputerName, [string] $UserSid) {
    $entries = @()
    if ($UserName -and -not (Test-PlaceholderUserName $UserName $false)) {
        $entries += New-EntryFromValue 'this-machine-user' 'the user name of the machine running this check' $UserName @() 'machine'
    }
    if ($ComputerName -and -not $ComputerName.ToUpperInvariant().StartsWith($TestbedComputerNamePrefix)) {
        $entries += New-EntryFromValue 'this-machine-name' 'the computer name of the machine running this check' $ComputerName @() 'machine'
    }
    # S-1-5-21-<a>-<b>-<c>-<rid>: <a> names the machine, or the domain, and every account of it has it.
    if ($UserSid -match '^S-1-5-21-(\d{6,10})-\d+-\d+-\d+$') {
        $entries += New-EntryFromValue 'this-machine-sid' 'the account SID of the machine running this check' $Matches[1] @() 'machine'
    }
    return @($entries)
}

# The private list and the machine's names as one catalog: entries deduplicated by hash (the
# private entry wins, with its allowances), and the matcher over them.
function New-Catalog($Private, $Machine) {
    $entries = New-Object System.Collections.ArrayList
    $seen = @{}
    foreach ($group in @($Private, $Machine)) {
        foreach ($e in @($group)) {
            if ($null -eq $e) { continue }
            if ($seen.ContainsKey($e.Hash)) { continue }
            $seen[$e.Hash] = $true
            [void]$entries.Add($e)
        }
    }
    Initialize-Matcher
    $hashes = [string[]]@($entries | ForEach-Object { $_.Hash })
    $firsts = [string[]]@($entries | ForEach-Object { $_.First })
    $words = [int[]]@($entries | ForEach-Object { $_.Words })
    return [pscustomobject]@{
        Entries = @($entries)
        Matcher = New-Object OutlookAIPersonalData.Matcher -ArgumentList $Salt, $hashes, $firsts, $words
    }
}

function Test-PathAllowed($Entry, [string] $Path) {
    if (-not $Path) { return $false }
    $p = $Path.Replace('\', '/')
    foreach ($a in @($Entry.AllowedIn)) {
        if ([string]::Equals($a, $p, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

function Get-TextPosition([int[]] $LineStarts, [int] $Offset) {
    return [OutlookAIPersonalData.TextShape]::Position($LineStarts, $Offset)
}

# Every finding in one text. $Path is repository-relative, or '' for a commit message. Each finding:
# Rule (an identifier's id or a generic rule), Kind, Line, Column, Length, Shown (masked, or '') and Value: the
# value itself in lower case, for the rules that take any value of a shape, so that one can be told from
# another. Value is compared and never printed. Findings an allowance covers are not returned.
function Find-PersonalData([string] $Text, [string] $Path, $Catalog) {
    $findings = New-Object System.Collections.ArrayList
    if ([string]::IsNullOrEmpty($Text)) { return @() }
    $spans = New-Object System.Collections.ArrayList
    foreach ($h in $Catalog.Matcher.Find($Text)) {
        $entry = $Catalog.Entries[$h.Entry]
        [void]$spans.Add(@($h.Start, ($h.Start + $h.Length)))
        if (Test-PathAllowed $entry $Path) { continue }
        [void]$findings.Add([pscustomobject]@{ Rule = $entry.Id; Kind = $entry.Kind; Line = $h.Line; Column = $h.Column; Length = $h.Length; Shown = '' })
    }
    $lineStarts = $null

    $emails = @()
    if ($Text.IndexOf('@') -ge 0) { $emails = $EmailRegex.Matches($Text) }
    foreach ($m in $emails) {
        $domain = $m.Groups['domain'].Value
        if (Test-AllowedEmail $m.Value $domain) { continue }
        if ($null -eq $lineStarts) { $lineStarts = [OutlookAIPersonalData.TextShape]::LineStarts($Text) }
        $pos = Get-TextPosition $lineStarts $m.Index
        [void]$findings.Add([pscustomobject]@{ Rule = 'email'; Kind = 'an e-mail address outside the reserved domains'; Line = $pos[0]; Column = $pos[1]; Length = $m.Length; Shown = (Get-MaskedValue $m.Value); Value = $m.Value.ToLowerInvariant() })
    }
    $paths = @()
    if (Test-Holds $Text @('users', 'documents and settings')) { $paths = $UserPathRegex.Matches($Text) }
    foreach ($m in $paths) {
        $user = $m.Groups['user'].Value
        $last = ($m.Groups['after'].Value.Length -eq 0)
        if (Test-PlaceholderUserName $user $last) { continue }
        if ($null -eq $lineStarts) { $lineStarts = [OutlookAIPersonalData.TextShape]::LineStarts($Text) }
        $pos = Get-TextPosition $lineStarts $m.Groups['user'].Index
        [void]$findings.Add([pscustomobject]@{ Rule = 'user-path'; Kind = 'a user profile path with a real-looking user name'; Line = $pos[0]; Column = $pos[1]; Length = $user.Length; Shown = (Get-MaskedValue $user); Value = $user.ToLowerInvariant() })
    }
    $slugs = @()
    if (Test-Holds $Text @('--users-')) { $slugs = $ClaudeSlugRegex.Matches($Text) }
    foreach ($m in $slugs) {
        $user = $m.Groups['user'].Value
        if (Test-PlaceholderUserName $user $false) { continue }
        if ($null -eq $lineStarts) { $lineStarts = [OutlookAIPersonalData.TextShape]::LineStarts($Text) }
        $pos = Get-TextPosition $lineStarts $m.Groups['user'].Index
        [void]$findings.Add([pscustomobject]@{ Rule = 'user-path'; Kind = 'a user profile path with a real-looking user name'; Line = $pos[0]; Column = $pos[1]; Length = $user.Length; Shown = (Get-MaskedValue $user); Value = $user.ToLowerInvariant() })
    }
    $keys = @()
    if ($Text.IndexOf('PRIVATE KEY', [System.StringComparison]::Ordinal) -ge 0) { $keys = $PrivateKeyRegex.Matches($Text) }
    foreach ($m in $keys) {
        if ($null -eq $lineStarts) { $lineStarts = [OutlookAIPersonalData.TextShape]::LineStarts($Text) }
        $pos = Get-TextPosition $lineStarts $m.Index
        [void]$findings.Add([pscustomobject]@{ Rule = 'private-key'; Kind = 'a private key block'; Line = $pos[0]; Column = $pos[1]; Length = $m.Length; Shown = '' })
    }
    $pcs = @()
    if (Test-Holds $Text @('DESKTOP-', 'LAPTOP-', 'WIN-')) { $pcs = $DefaultComputerNameRegex.Matches($Text) }
    foreach ($m in $pcs) {
        # The machine's own name is already an identifier hit: one finding per place.
        $covered = $false
        foreach ($s in $spans) { if ($m.Index -lt $s[1] -and ($m.Index + $m.Length) -gt $s[0]) { $covered = $true; break } }
        if ($covered) { continue }
        if ($null -eq $lineStarts) { $lineStarts = [OutlookAIPersonalData.TextShape]::LineStarts($Text) }
        $pos = Get-TextPosition $lineStarts $m.Index
        [void]$findings.Add([pscustomobject]@{ Rule = 'machine-name'; Kind = 'a Windows default computer name'; Line = $pos[0]; Column = $pos[1]; Length = $m.Length; Shown = (Get-MaskedValue $m.Value); Value = $m.Value.ToLowerInvariant() })
    }
    return @($findings)
}

# A file's name as it may be printed: a star for every character of what its name itself holds. -Findings is
# what Find-PersonalData finds in the name, which is one line.
function Get-PathLabel([string] $Path, $Findings) {
    $shown = $Path.ToCharArray()
    foreach ($f in @($Findings)) {
        if ($null -eq $f) { continue }
        for ($i = $f.Column - 1; $i -lt $f.Column - 1 + $f.Length; $i++) { $shown[$i] = [char]'*' }
    }
    return (-join $shown)
}

# What is wrong with a file's name alone: a key file, and personal data in the name, a binary file's too.
function Get-NameFailures([string] $Path, [string] $Label, $Findings) {
    if (Test-KeyFilePath $Path) { "$Label  key-file - a key or certificate file; .gitignore keeps these out" }
    $groups = Group-Findings $Findings
    foreach ($rule in @($groups.Keys | Sort-Object)) { "$Label  the file's own name holds $rule - $($groups[$rule].Kind)" }
}

# Findings counted per rule: rule -> @{ Rule; Count; Lines; Kind; Shown }. With -ByValue per rule and value,
# so that two e-mail addresses are two groups.
function Group-Findings($Findings, [switch] $ByValue) {
    $groups = @{}
    foreach ($f in @($Findings)) {
        if ($null -eq $f) { continue }
        $key = [string]$f.Rule
        if ($ByValue) { $key += "`n$($f.Value)" }
        if (-not $groups.ContainsKey($key)) { $groups[$key] = [pscustomobject]@{ Rule = $f.Rule; Kind = $f.Kind; Count = 0; Lines = New-Object System.Collections.ArrayList; Shown = New-Object System.Collections.ArrayList } }
        $g = $groups[$key]
        $g.Count++
        [void]$g.Lines.Add($f.Line)
        if ($f.Shown -and -not $g.Shown.Contains($f.Shown)) { [void]$g.Shown.Add($f.Shown) }
    }
    return $groups
}

# A finding as one line: where, which rule, what kind, the masked value. Never the value.
function Format-Finding([string] $Path, $Group, [string] $Extra) {
    $where = $Path
    if (-not $where) { $where = '(commit message)' }
    $lines = @($Group.Lines | Select-Object -First 8) -join ','
    $more = ''
    if ($Group.Lines.Count -gt 8) { $more = ",..." }
    $shown = ''
    if ($Group.Shown.Count -gt 0) { $shown = ' [' + (@($Group.Shown | Select-Object -First 3) -join ', ') + ']' }
    return "${where}:$lines$more  $($Group.Rule) - $($Group.Kind)$shown$Extra"
}

# The baseline's verdict for one file: rule -> ceiling, against what was found.
function Compare-Baseline([string] $Path, $Groups, $Baseline) {
    $over = @()
    $under = @()
    $ceilings = @{}
    foreach ($b in @($Baseline)) {
        if ($null -eq $b) { continue }
        if ([string]::Equals($b.path, $Path, [System.StringComparison]::OrdinalIgnoreCase)) { $ceilings[[string]$b.rule] = [int]$b.count }
    }
    foreach ($rule in @($Groups.Keys | Sort-Object)) {
        $g = $Groups[$rule]
        $ceiling = 0
        if ($ceilings.ContainsKey($rule)) { $ceiling = $ceilings[$rule] }
        if ($g.Count -gt $ceiling) { $over += [pscustomobject]@{ Group = $g; Ceiling = $ceiling } }
        elseif ($g.Count -lt $ceiling) { $under += [pscustomobject]@{ Rule = $rule; Count = $g.Count; Ceiling = $ceiling } }
    }
    foreach ($rule in @($ceilings.Keys | Sort-Object)) {
        if (-not $Groups.ContainsKey($rule) -and $ceilings[$rule] -gt 0) { $under += [pscustomobject]@{ Rule = $rule; Count = 0; Ceiling = $ceilings[$rule] } }
    }
    return [pscustomobject]@{ Over = @($over); Under = @($under) }
}

# A unified diff as files: Path, Added (line, text), Removed (text), and whether the file is new. Renamed
# files are their new path. The unchanged lines around a change stand in both Added and Removed, so a value
# whose first half stood there already is found with its second half. Each hunk starts with one word of its
# own, so that the last word of one and the first of the next are not read as one value.
function ConvertFrom-UnifiedDiff([string] $DiffText) {
    $files = New-Object System.Collections.ArrayList
    $current = $null
    $newLine = 0
    $inHunk = $false
    foreach ($raw in ($DiffText -split "`n")) {
        $line = $raw.TrimEnd("`r")
        if ($line.StartsWith('diff --git ')) {
            $current = [pscustomobject]@{ Path = ''; IsNew = $false; Added = New-Object System.Collections.ArrayList; Removed = New-Object System.Collections.ArrayList }
            [void]$files.Add($current)
            $inHunk = $false
            # "a/<p> b/<p>": the path of a file that is not renamed, and the only place a binary file,
            # which has no --- and +++ lines, says it.
            $pair = $line.Substring(11)
            if ($pair.Length -ge 7 -and (($pair.Length - 5) % 2) -eq 0) {
                $half = ($pair.Length - 5) / 2
                $a = $pair.Substring(0, 2 + $half)
                $b = $pair.Substring(2 + $half)
                if ($a.StartsWith('a/') -and $b -ceq (' b/' + $a.Substring(2))) { $current.Path = $a.Substring(2) }
            }
            continue
        }
        if ($null -eq $current) { continue }
        if (-not $inHunk) {
            # The header: what it says about the file. A content line is never read as one.
            if ($line.StartsWith('new file mode')) { $current.IsNew = $true; continue }
            if ($line.StartsWith('rename to ')) { $current.Path = $line.Substring(10); $current.IsNew = $true; continue }
            if ($line.StartsWith('+++ ')) {
                $p = $line.Substring(4)
                if ($p.StartsWith('"') -and $p.EndsWith('"')) { $p = $p.Substring(1, $p.Length - 2) }
                if ($p.StartsWith('b/')) { $current.Path = $p.Substring(2) }
                continue
            }
            if ($line.StartsWith('--- ')) {
                # A deleted file's only path: kept so that what the deletion removes is counted.
                $p = $line.Substring(4)
                if ($p.StartsWith('"') -and $p.EndsWith('"')) { $p = $p.Substring(1, $p.Length - 2) }
                if ($p.StartsWith('a/') -and -not $current.Path) { $current.Path = $p.Substring(2) }
                continue
            }
        }
        if ($line.StartsWith('@@')) {
            $m = [regex]::Match($line, '^@@ -\d+(?:,\d+)? \+(\d+)(?:,\d+)? @@')
            if ($m.Success) {
                $newLine = [int]$m.Groups[1].Value
                $inHunk = $true
                [void]$current.Added.Add([pscustomobject]@{ Line = $newLine; Text = 'oaihunk' })
                [void]$current.Removed.Add('oaihunk')
            }
            continue
        }
        if (-not $inHunk) { continue }
        if ($line.StartsWith('+')) {
            [void]$current.Added.Add([pscustomobject]@{ Line = $newLine; Text = $line.Substring(1) })
            $newLine++
            continue
        }
        if ($line.StartsWith('-')) {
            [void]$current.Removed.Add($line.Substring(1))
            continue
        }
        if ($line.StartsWith(' ')) {
            [void]$current.Added.Add([pscustomobject]@{ Line = $newLine; Text = $line.Substring(1) })
            [void]$current.Removed.Add($line.Substring(1))
            $newLine++
        }
    }
    return @($files)
}

# What a diff adds: per file, rule and value, the occurrences added minus those removed. Anything above
# zero fails; a line moved within a file, or edited around its value, adds nothing, and one real address in
# the place of another does. A new file can fail by its name alone.
function Get-DiffFindings($Files, $Catalog) {
    $failures = @()
    foreach ($f in @($Files)) {
        if (-not $f.Path) { continue }
        $nameFindings = @(Find-PersonalData $f.Path '' $Catalog)
        $label = Get-PathLabel $f.Path $nameFindings
        if ($f.IsNew) { $failures += @(Get-NameFailures $f.Path $label $nameFindings) }
        $addedText = (@($f.Added | ForEach-Object { $_.Text }) -join "`n")
        $removedText = (@($f.Removed) -join "`n")
        $added = Group-Findings (Find-PersonalData $addedText $f.Path $Catalog) -ByValue
        $removed = Group-Findings (Find-PersonalData $removedText $f.Path $Catalog) -ByValue
        foreach ($key in @($added.Keys | Sort-Object)) {
            $g = $added[$key]
            $gone = 0
            if ($removed.ContainsKey($key)) { $gone = $removed[$key].Count }
            if ($g.Count -le $gone) { continue }
            # A line of the added text is a 1-based position in Added: map it to the file's line.
            $fileLines = New-Object System.Collections.ArrayList
            foreach ($l in $g.Lines) { [void]$fileLines.Add($f.Added[$l - 1].Line) }
            $g.Lines = $fileLines
            $failures += (Format-Finding $label $g "  (+$($g.Count - $gone))")
        }
    }
    return @($failures)
}

# A commit message as git keeps it: everything up to the scissors line of `git commit -v`.
function Get-MessageText([string] $Raw) {
    $lines = @($Raw -split "`r?`n")
    $kept = New-Object System.Collections.ArrayList
    foreach ($l in $lines) {
        if ($l -match '^. -+ >8 -+$') { break }
        [void]$kept.Add($l)
    }
    return ($kept -join "`n")
}

function Get-MessageFindings([string] $Message, $Catalog, [string] $Label) {
    $groups = Group-Findings (Find-PersonalData $Message '' $Catalog)
    $out = @()
    foreach ($rule in @($groups.Keys | Sort-Object)) { $out += (Format-Finding $Label $groups[$rule] '') }
    return @($out)
}

# git's pre-push input: one line per ref, "<local ref> <local oid> <remote ref> <remote oid>".
function ConvertFrom-PrePushInput([string] $Text) {
    $refs = @()
    foreach ($raw in @($Text -split "`r?`n")) {
        $parts = @($raw.Trim() -split '\s+')
        if ($parts.Count -ne 4) { continue }
        if ($parts[1] -match '^0+$') { continue }   # a deletion sends nothing
        $refs += [pscustomobject]@{ LocalRef = $parts[0]; LocalOid = $parts[1]; RemoteRef = $parts[2]; RemoteOid = $parts[3] }
    }
    return @($refs)
}

# ---------------------------------------------------------------------------------------------
# Lists.
# ---------------------------------------------------------------------------------------------

function Read-CommittedList([string] $Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "the committed baseline $Path does not exist" }
    $text = [System.IO.File]::ReadAllText($Path)
    # Nothing about an identifier is committed, a hash of it included.
    if ($text -match '"(identifiers|sha256|first)"\s*:') { throw "$Path carries identifiers or their hashes; every one of them belongs in the private list only" }
    $json = $text | ConvertFrom-Json
    return [pscustomobject]@{ Baseline = @($json.baseline | Where-Object { $null -ne $_ }); Raw = $json }
}

# Every row counts or the list is refused: a check with part of the list, or none of it, would pass. A refusal
# names the row, and not what stands in it - as Windows PowerShell's own message about bad JSON does.
function Read-PrivateList([string] $Path) {
    $text = [System.IO.File]::ReadAllText($Path)
    try { $json = $text | ConvertFrom-Json } catch { throw 'it is not JSON' }
    $rows = @($json.identifiers | Where-Object { $null -ne $_ })
    if ($rows.Count -eq 0) { throw 'it has no row under "identifiers"' }
    $entries = @()
    foreach ($i in $rows) {
        if (-not (ConvertTo-NormalizedIdentifier ([string]$i.value))) { throw "row $($entries.Count + 1) of $($rows.Count) has no value with a letter or a digit in it" }
        $id = [string]$i.id
        if (-not $id) { $id = 'private' }
        $kind = [string]$i.kind
        if (-not $kind) { $kind = 'an identifier on the private list' }
        $entries += New-EntryFromValue $id $kind ([string]$i.value) @($i.allowedIn) 'private'
    }
    return @($entries)
}

# The main checkout of the repository a path belongs to: the folder holding git's common directory.
function Get-MainCheckoutRoot([string] $Root) {
    $r = Invoke-Git -Arguments @('rev-parse', '--path-format=absolute', '--git-common-dir') -WorkingDirectory $Root
    if ($null -eq $r -or $r.ExitCode -ne 0) { return $null }
    $common = $r.Out.Trim()
    if (-not $common) { return $null }
    if ((Split-Path -Leaf $common) -ne '.git') { return $null }
    return (Split-Path -Parent $common)
}

function Resolve-PrivateListPath([string] $Root) {
    if ($IdentifiersFile) { return $IdentifiersFile }
    $local = Join-Path $Root $PrivateListRelative
    if (Test-Path -LiteralPath $local -PathType Leaf) { return $local }
    $main = Get-MainCheckoutRoot $Root
    if ($main) {
        $shared = Join-Path $main $PrivateListRelative
        if (Test-Path -LiteralPath $shared -PathType Leaf) { return $shared }
    }
    return $null
}

function Get-CurrentMachine {
    $sid = ''
    try { $sid = ([System.Security.Principal.WindowsIdentity]::GetCurrent()).User.Value } catch { $sid = '' }
    return [pscustomobject]@{ UserName = [Environment]::UserName; ComputerName = [Environment]::MachineName; UserSid = $sid }
}

# ---------------------------------------------------------------------------------------------
# Git, through System.Diagnostics.Process: UTF-8 both ways whatever the console's code page, and no
# window. PowerShell's own call decodes git's output in the console's code page under Windows PowerShell
# 5.1, which would garble a path or a value that is not ASCII.
# ---------------------------------------------------------------------------------------------

function ConvertTo-ArgumentString([string[]] $Arguments) {
    $parts = foreach ($a in $Arguments) {
        if ($a -notmatch '[\s"]' -and $a.Length -gt 0) { $a; continue }
        # CommandLineToArgvW: backslashes before a quote are doubled, and so are those at the end.
        $escaped = [regex]::Replace($a, '(\\*)"', { param($m) ($m.Groups[1].Value * 2) + '\"' })
        $escaped = [regex]::Replace($escaped, '(\\+)$', { param($m) $m.Groups[1].Value * 2 })
        '"' + $escaped + '"'
    }
    return ($parts -join ' ')
}

function Invoke-Git([string[]] $Arguments, [string] $WorkingDirectory, [string] $InputText) {
    $git = Get-Command git -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($null -eq $git) { return $null }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $git.Path
    $psi.Arguments = ConvertTo-ArgumentString (@('-c', 'core.quotePath=false') + $Arguments)
    $psi.WorkingDirectory = $WorkingDirectory
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.RedirectStandardInput = $true
    $psi.StandardOutputEncoding = New-Object System.Text.UTF8Encoding($false)
    $psi.StandardErrorEncoding = New-Object System.Text.UTF8Encoding($false)
    # With a console set to UTF-8, .NET Framework would put a byte order mark before the first line git reads.
    if ([Console]::InputEncoding.GetPreamble().Length -gt 0) { [Console]::InputEncoding = New-Object System.Text.UTF8Encoding($false) }
    $p = [System.Diagnostics.Process]::Start($psi)
    $errTask = $p.StandardError.ReadToEndAsync()
    # Written whole and closed before the output is read: the one command given input here, git log
    # --stdin, reads all of it before it writes anything.
    $stdin = New-Object System.IO.StreamWriter($p.StandardInput.BaseStream, (New-Object System.Text.UTF8Encoding($false)))
    if ($InputText) { $stdin.Write($InputText) }
    $stdin.Close()
    $out = $p.StandardOutput.ReadToEnd()
    $p.WaitForExit()
    return [pscustomobject]@{ ExitCode = $p.ExitCode; Out = $out; Err = $errTask.Result }
}

# ---------------------------------------------------------------------------------------------
# The tree.
# ---------------------------------------------------------------------------------------------

# Repository-relative paths, forward slashes: what git tracks, or - when git lists nothing, as on the build
# VM, where the commit arrives as a `git archive` - every file but build output and scratch.
function Get-TreeFiles([string] $Root, [bool] $WithUntracked) {
    $listing = @('ls-files', '-z')
    if ($WithUntracked) { $listing += @('--cached', '--others', '--exclude-standard') }
    $r = Invoke-Git -Arguments $listing -WorkingDirectory $Root
    if ($null -ne $r -and $r.ExitCode -eq 0) {
        return [pscustomobject]@{ Files = @($r.Out.Split([char]0) | Where-Object { $_ }); Source = 'git ls-files' }
    }
    $rootFull = (Resolve-Path -LiteralPath $Root).ProviderPath.TrimEnd('\')
    $files = New-Object System.Collections.ArrayList
    $stack = New-Object System.Collections.Stack
    $stack.Push($rootFull)
    while ($stack.Count -gt 0) {
        $dir = $stack.Pop()
        foreach ($d in [System.IO.Directory]::GetDirectories($dir)) {
            if ($WalkSkipDirectories -contains (Split-Path -Leaf $d)) { continue }
            $stack.Push($d)
        }
        foreach ($f in [System.IO.Directory]::GetFiles($dir)) {
            [void]$files.Add($f.Substring($rootFull.Length + 1).Replace('\', '/'))
        }
    }
    return [pscustomobject]@{ Files = @($files | Sort-Object); Source = 'a walk of the folder (git lists nothing)' }
}

# A file's text, or $null for a binary one.
function Read-TextFile([string] $FullPath) {
    $ext = [System.IO.Path]::GetExtension($FullPath).ToLowerInvariant()
    if ($BinaryExtensions -contains $ext) { return $null }
    $bytes = [System.IO.File]::ReadAllBytes($FullPath)
    $probe = [Math]::Min($bytes.Length, 8192)
    $isUtf16 = ($bytes.Length -ge 2 -and (($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) -or ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF)))
    if (-not $isUtf16 -and $probe -gt 0 -and [Array]::IndexOf($bytes, [byte]0, 0, $probe) -ge 0) { return $null }
    $stream = New-Object System.IO.MemoryStream(, $bytes)
    $reader = New-Object System.IO.StreamReader($stream, (New-Object System.Text.UTF8Encoding($false)), $true)
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Test-GitIgnoreCoversKeys([string] $Root) {
    $path = Join-Path $Root '.gitignore'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return @($KeyFileIgnoreRules) }
    $lines = @([System.IO.File]::ReadAllLines($path) | ForEach-Object { $_.Trim() })
    return @($KeyFileIgnoreRules | Where-Object { $lines -notcontains $_ })
}

# The whole check of a tree. Returns the verdict and what it saw; prints nothing.
function Invoke-TreeCheck([string] $Root, $Catalog, $Baseline, [bool] $WithUntracked) {
    $tree = Get-TreeFiles $Root $WithUntracked
    $failures = New-Object System.Collections.ArrayList
    $notices = New-Object System.Collections.ArrayList
    $report = New-Object System.Collections.ArrayList
    $scanned = 0
    foreach ($rel in @($tree.Files)) {
        $full = Join-Path $Root $rel
        if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { continue }
        $nameFindings = @(Find-PersonalData $rel '' $Catalog)
        $label = Get-PathLabel $rel $nameFindings
        $failures.AddRange(@(Get-NameFailures $rel $label $nameFindings))
        $text = Read-TextFile $full
        if ($null -eq $text) { continue }
        $scanned++
        $groups = Group-Findings (Find-PersonalData $text $rel $Catalog)
        foreach ($rule in @($groups.Keys | Sort-Object)) {
            [void]$report.Add([ordered]@{ path = $label; rule = $rule; count = $groups[$rule].Count; lines = @($groups[$rule].Lines) })
        }
        $verdict = Compare-Baseline $rel $groups $Baseline
        foreach ($o in $verdict.Over) {
            $extra = ''
            if ($o.Ceiling -gt 0) { $extra = "  ($($o.Group.Count), baseline $($o.Ceiling))" }
            [void]$failures.Add((Format-Finding $label $o.Group $extra))
        }
        foreach ($u in $verdict.Under) {
            [void]$notices.Add("${label}: $($u.Rule) $($u.Count), below its baseline of $($u.Ceiling) - lower the ceiling in personal-data.json")
        }
    }
    # Baseline entries naming a file the tree no longer has.
    $present = @{}
    foreach ($rel in @($tree.Files)) { $present[$rel.ToLowerInvariant()] = $true }
    foreach ($b in @($Baseline)) {
        if ($null -eq $b) { continue }
        if (-not $present.ContainsKey(([string]$b.path).ToLowerInvariant())) { [void]$notices.Add("$(Get-PathLabel ([string]$b.path) (Find-PersonalData ([string]$b.path) '' $Catalog)): not in the tree any more - delete its baseline entry") }
    }
    $missingRules = @(Test-GitIgnoreCoversKeys $Root)
    if ($missingRules.Count -gt 0) {
        [void]$failures.Add(".gitignore  no longer ignores $($missingRules -join ', '): those rules keep key and certificate files out of every commit")
    }
    return [pscustomobject]@{ Failures = @($failures); Notices = @($notices); Report = @($report); Scanned = $scanned; Files = @($tree.Files).Count; Source = $tree.Source }
}

# ---------------------------------------------------------------------------------------------
# Self-test.
# ---------------------------------------------------------------------------------------------
function Invoke-SelfTest {
    # Dot-sourced here and only here: the git hooks run a copy of this file from .git\hooks, where
    # ScriptHelpers.ps1 is not, and never with -SelfTest.
    . (Join-Path $PSScriptRoot '..\..\Testbed\guest\ScriptHelpers.ps1')
    Start-SelfTest
    $script:PrivateListState = 'identifiers not reached'

    Write-Host "Tools/Checks/check-personal-data.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    Write-Host ''
    Initialize-Matcher

    # Every synthetic value that would trip a generic rule is put together here from parts, so that this
    # file never holds one: the tree check at the end reads this file too.
    $at = '@'
    $realDomain = 'zqx' + 'corp' + '.nl'
    $realAddress = 'p.someone' + $at + $realDomain
    $realUser = 'wilma' + 'zandvoort'
    $keyBlock = '-----BEGIN ' + 'RSA PRIVATE KEY-----'
    $defaultPc = 'DESKTOP-' + 'AB12CD3'

    Write-Host '== words and hashes =='
    Assert-SelfTestEqual 'a value is its lower-case words, one space apart' 'ab cd ef 12' (ConvertTo-NormalizedIdentifier 'Ab-Cd  EF.12')
    Assert-SelfTestEqual 'an address is its words' 'someone example net' (ConvertTo-NormalizedIdentifier ('Someone' + $at + 'Example.NET'))
    Assert-SelfTestEqual 'letters with diacritics are letters' ('zo' + [char]0x00EB + ' m' + [char]0x00FC + 'ller') (ConvertTo-NormalizedIdentifier ('Zo' + [char]0x00EB + ' M' + [char]0x00FC + 'ller'))
    Assert-SelfTestEqual 'the salt is pinned' 'OutlookAI personal data v1|' $Salt
    $pinned = Get-IdentifierHash 'Zebra Finch'
    Assert-SelfTestEqual 'the hash is SHA-256 of the salt and the normalized words, pinned' 'c685da9104cb8e753c6079885f3e75e8c00777450cf040f8e357298b91ed6693' $pinned
    Assert-SelfTestEqual 'the same words in another case and punctuation hash alike' $pinned (Get-IdentifierHash 'zebra-FINCH')

    $zebra = New-EntryFromValue 'pdx1' 'a synthetic bird' 'zebrafinch' @('LICENSE') 'private'
    $pair = New-EntryFromValue 'pdx2' 'a synthetic pair' 'lorem ipsum' @() 'private'
    Assert-SelfTestEqual 'a value of two words is found by its first' "2 $(Get-IdentifierHash 'lorem')" "$($pair.Words) $($pair.First)"
    Assert-SelfTestEqual 'a value of one word has no first' '1 ' "$($zebra.Words) $($zebra.First)"
    $catalog = New-Catalog @($zebra, $pair) @()

    Write-Host ''
    Write-Host '== known identifiers =='
    $f = @(Find-PersonalData "one`nThe ZebraFinch sang" 'Docs/x.md' $catalog)
    Assert-SelfTestEqual 'a word is found whatever its case' 'pdx1 2 5' ("$($f[0].Rule) $($f[0].Line) $($f[0].Column)")
    Assert-SelfTestEqual 'never inside a longer word' 0 @(Find-PersonalData 'zebrafinches and xzebrafinch' 'Docs/x.md' $catalog).Count
    Assert-SelfTestEqual 'two words across punctuation' 'pdx2' @(Find-PersonalData ('lorem' + $at + 'ipsum.example') 'Docs/x.md' $catalog)[0].Rule
    Assert-SelfTestEqual 'two words across a line break' 'pdx2 1' ("$(@(Find-PersonalData "lorem`r`n  ipsum" 'Docs/x.md' $catalog)[0].Rule) $(@(Find-PersonalData "lorem`r`n  ipsum" 'Docs/x.md' $catalog)[0].Line)")
    Assert-SelfTestEqual 'not with a word between them' 0 @(Find-PersonalData 'lorem dolor ipsum' 'Docs/x.md' $catalog).Count
    Assert-SelfTestEqual 'an allowance covers its file' 0 @(Find-PersonalData 'Copyright ZebraFinch' 'LICENSE' $catalog).Count
    Assert-SelfTestEqual 'and only its file' 1 @(Find-PersonalData 'Copyright ZebraFinch' 'Docs/LICENSE.md' $catalog).Count
    Assert-SelfTestEqual 'a finding carries no value' '' @(Find-PersonalData 'zebrafinch' 'x.cs' $catalog)[0].Shown
    $twice = New-Catalog @($zebra) @((New-EntryFromValue 'this-machine-user' 'the same value, as a machine name' 'ZEBRAFINCH' @() 'machine'))
    Assert-SelfTestEqual 'a machine name equal to a listed value adds no second entry' 1 @($twice.Entries).Count
    Assert-SelfTestEqual 'and the listed one keeps its allowance' 0 @(Find-PersonalData 'zebrafinch' 'LICENSE' $twice).Count

    Write-Host ''
    Write-Host '== the machine running the check =='
    $machine = @(Get-MachineEntries $realUser ('PC' + '4711') 'S-1-5-21-1234567890-2345678901-3456789012-1001')
    Assert-SelfTestEqual 'its user, its computer and its SID are identifiers' 'this-machine-user this-machine-name this-machine-sid' (@($machine | ForEach-Object { $_.Id }) -join ' ')
    $mc = New-Catalog @() $machine
    Assert-SelfTestEqual 'its user name is found in a sentence' 'this-machine-user' @(Find-PersonalData "logged on as $realUser here" 'x.md' $mc)[0].Rule
    Assert-SelfTestEqual 'its SID by the part that names the machine' 'this-machine-sid' @(Find-PersonalData 'S-1-5-21-1234567890-1-2-500' 'x.md' $mc)[0].Rule
    Assert-SelfTestEqual 'a testbed VM and its account are not' 0 @(Get-MachineEntries 'vmadmin' 'OAI-BUILD' '').Count

    Write-Host ''
    Write-Host '== generic shapes =='
    Assert-SelfTestEqual 'an address at a real domain is found, masked' ('p***@z***.nl') @(Find-PersonalData "mail $realAddress now" 'x.cs' $catalog)[0].Shown
    foreach ($ok in @(('a' + $at + 'example.com'), ('tier' + $at + 'vm.invalid'), ('x' + $at + 'mail.example'), ('y' + $at + 'host.test'), ('carol' + $at + 'example.com.ost'), ('git' + $at + 'github.com'), ('noreply' + $at + 'anthropic.com'), ('1+k' + $at + 'users.noreply.github.com'))) {
        Assert-SelfTestEqual "reserved or public by design: $(Get-MaskedValue $ok)" 0 @(Find-PersonalData $ok 'x.cs' $catalog | Where-Object { $_.Rule -eq 'email' }).Count
    }
    Assert-SelfTestEqual 'a profile path with a real-looking name is found' 'user-path' @(Find-PersonalData ('C:\Users\' + $realUser + '\AppData') 'x.md' $catalog)[0].Rule
    Assert-SelfTestEqual 'escaped as JSON too' 'user-path' @(Find-PersonalData ('"C:\\Users\\' + $realUser + '\\Documents"') 'x.json' $catalog)[0].Rule
    Assert-SelfTestEqual 'and as a file URL' 'user-path' @(Find-PersonalData ('file:///C:/Users/' + $realUser + '/x.vsto') 'x.ps1' $catalog)[0].Rule
    Assert-SelfTestEqual 'and as a Claude project folder' 'user-path' @(Find-PersonalData ('C--Users-' + $realUser + '-Downloads') 'x.md' $catalog)[0].Rule
    foreach ($ok in @('C:\Users\<user>\AppData', 'C:\Users\%USERNAME%\x', 'C:\Users\$env:USERNAME\x', 'C:\Users\vmadmin\Documents', 'C:\Users\Public\x', 'C:\Users\x\AppData', 'file:///C:/Users/x.vsto', 'C:\Users\...\x', 'C:\Users\tester\AppData')) {
        Assert-SelfTestEqual "a placeholder path: $ok" 0 @(Find-PersonalData $ok 'x.cs' $catalog).Count
    }
    Assert-SelfTestEqual 'a private key block is found' 'private-key' @(Find-PersonalData "x`n$keyBlock`nMIIE" 'x.txt' $catalog)[0].Rule
    Assert-SelfTestEqual 'a public certificate block is not' 0 @(Find-PersonalData ('-----BEGIN ' + 'CERTIFICATE-----') 'x.txt' $catalog).Count
    Assert-SelfTestEqual 'a Windows default computer name is found' 'machine-name' @(Find-PersonalData "host $defaultPc." 'x.md' $catalog)[0].Rule
    Assert-SelfTestEqual 'a testbed name is not' 0 @(Find-PersonalData 'WIN-CLEAN and OAI-BUILD' 'x.md' $catalog).Count
    foreach ($p in @('a.pfx', 'b/c.P12', 'k.snk', 'x.pem', 'y.key')) { Assert-SelfTestEqual "a key file by name: $p" $true (Test-KeyFilePath $p) }
    Assert-SelfTestEqual 'a keys.json is not' $false (Test-KeyFilePath 'keys.json')

    Write-Host ''
    Write-Host '== the baseline =='
    $groups = Group-Findings @([pscustomobject]@{ Rule = 'pdx1'; Kind = 'k'; Line = 3; Column = 1; Shown = '' }, [pscustomobject]@{ Rule = 'pdx1'; Kind = 'k'; Line = 9; Column = 1; Shown = '' })
    $base = @([pscustomobject]@{ path = 'T/a.cs'; rule = 'pdx1'; count = 2 })
    Assert-SelfTestEqual 'as many as the ceiling passes' '0 0' ("$(@((Compare-Baseline 'T/a.cs' $groups $base).Over).Count) $(@((Compare-Baseline 'T/a.cs' $groups $base).Under).Count)")
    $low = @([pscustomobject]@{ path = 'T/a.cs'; rule = 'pdx1'; count = 1 })
    Assert-SelfTestEqual 'one more fails' 1 @((Compare-Baseline 'T/a.cs' $groups $low).Over).Count
    $high = @([pscustomobject]@{ path = 'T/a.cs'; rule = 'pdx1'; count = 5 })
    Assert-SelfTestEqual 'fewer is a notice, not a failure' '0 1' ("$(@((Compare-Baseline 'T/a.cs' $groups $high).Over).Count) $(@((Compare-Baseline 'T/a.cs' $groups $high).Under).Count)")
    Assert-SelfTestEqual 'a ceiling is per file' 1 @((Compare-Baseline 'T/b.cs' $groups $base).Over).Count

    Write-Host ''
    Write-Host '== the hooks: what a diff adds, a message, a push =='
    $diff = @(
        'diff --git a/T/a.cs b/T/a.cs',
        'index 1111111..2222222 100644',
        '--- a/T/a.cs',
        '+++ b/T/a.cs',
        '@@ -10,1 +10,1 @@',
        '-    var s = "zebrafinch one";',
        '+    var s = "zebrafinch two";',
        '@@ -20,0 +21,2 @@',
        '+    // nothing here',
        '+    var t = "lorem ipsum";',
        'diff --git a/K/new.pfx b/K/new.pfx',
        'new file mode 100644',
        'index 0000000..3333333',
        'Binary files /dev/null and b/K/new.pfx differ',
        'diff --git a/D/zebrafinch-notes.md b/D/zebrafinch-notes.md',
        'new file mode 100644',
        '--- /dev/null',
        '+++ b/D/zebrafinch-notes.md',
        '@@ -0,0 +1 @@',
        '+nothing personal'
    ) -join "`n"
    $files = @(ConvertFrom-UnifiedDiff $diff)
    Assert-SelfTestEqual 'a diff is its files' @('T/a.cs', 'K/new.pfx', 'D/zebrafinch-notes.md') (@($files | ForEach-Object { $_.Path }))
    Assert-SelfTestEqual 'with the new-file lines numbered' '10 21 22' (@($files[0].Added | Where-Object { $_.Text -cne 'oaihunk' } | ForEach-Object { $_.Line }) -join ' ')
    $diffFailures = @(Get-DiffFindings $files $catalog)
    Assert-SelfTestEqual 'an edited line that keeps its value adds nothing; a new pair does' 1 @($diffFailures | Where-Object { $_.StartsWith('T/a.cs:22  pdx2') }).Count
    Assert-SelfTestEqual 'and nothing else in that file' 1 @($diffFailures | Where-Object { $_.StartsWith('T/a.cs') }).Count
    Assert-SelfTestEqual 'a new key file fails by its name' 1 @($diffFailures | Where-Object { $_.StartsWith('K/new.pfx  key-file') }).Count
    Assert-SelfTestEqual 'a new file whose name holds an identifier fails, and is named without it' 1 @($diffFailures | Where-Object { $_.StartsWith('D/**********-notes.md  the file''s own name holds pdx1') }).Count
    $named = @(
        'diff --git a/D/zebrafinch-notes.md b/D/zebrafinch-notes.md', 'new file mode 100644', '--- /dev/null', '+++ b/D/zebrafinch-notes.md', '@@ -0,0 +1 @@', '+lorem ipsum',
        "diff --git a/D/$realAddress.txt b/D/$realAddress.txt", 'new file mode 100644', '--- /dev/null', "+++ b/D/$realAddress.txt", '@@ -0,0 +1 @@', '+nothing personal',
        "diff --git a/D/$defaultPc.png b/D/$defaultPc.png", 'new file mode 100644', 'index 0000000..3333333', "Binary files /dev/null and b/D/$defaultPc.png differ",
        'diff --git a/K/zebrafinch.pfx b/K/zebrafinch.pfx', 'new file mode 100644', 'index 0000000..3333333', 'Binary files /dev/null and b/K/zebrafinch.pfx differ'
    ) -join "`n"
    $namedFailures = @(Get-DiffFindings @(ConvertFrom-UnifiedDiff $named) $catalog)
    Assert-SelfTestEqual 'no finding prints what a file''s name holds: not one on the name, on what stands in the file, or on a key file' 0 @($namedFailures | Where-Object { $_ -match ('zebrafinch|zqx' + 'corp|AB12' + 'CD3') }).Count
    Assert-SelfTestEqual 'and each says which' 'pdx1 pdx2 email machine-name key-file pdx1' (@($namedFailures | ForEach-Object { [regex]::Match($_, 'pdx\d|email|machine-name|key-file').Value }) -join ' ')
    $context = { param($lines) @(Get-DiffFindings @(ConvertFrom-UnifiedDiff ((@('diff --git a/T/e.md b/T/e.md', '--- a/T/e.md', '+++ b/T/e.md') + $lines) -join "`n")) $catalog) }
    Assert-SelfTestEqual 'the second half of a value written under its first half is found' 'T/e.md:9  pdx2 - a synthetic pair  (+1)' (@(& $context @('@@ -8,3 +8,4 @@', ' x', ' lorem', '+ipsum and more', ' y')) -join ' | ')
    Assert-SelfTestEqual 'halves that two places of a file got are no value' '' (@(& $context @('@@ -3,1 +3,2 @@', ' x', '+lorem', '@@ -20,1 +21,2 @@', '+ipsum', ' y')) -join ' | ')
    Assert-SelfTestEqual 'and a value that stood beside a change already adds nothing' '' (@(& $context @('@@ -3,2 +3,3 @@', ' zebrafinch', '+new words', ' lorem ipsum')) -join ' | ')
    $moved = @(
        'diff --git a/T/b.cs b/T/b.cs', '--- a/T/b.cs', '+++ b/T/b.cs',
        '@@ -3,1 +2,0 @@', '-x zebrafinch', '@@ -9,0 +9,1 @@', '+x zebrafinch'
    ) -join "`n"
    Assert-SelfTestEqual 'a line moved within a file adds nothing' 0 @(Get-DiffFindings @(ConvertFrom-UnifiedDiff $moved) $catalog).Count
    $changedLine = { param($old, $new) @(Get-DiffFindings @(ConvertFrom-UnifiedDiff (@('diff --git a/T/c.cs b/T/c.cs', '--- a/T/c.cs', '+++ b/T/c.cs', '@@ -3,1 +3,1 @@', "-$old", "+$new") -join "`n")) $catalog) }
    $otherAddress = 'another' + $at + 'zonder.nl'
    Assert-SelfTestEqual 'an address on an edited line that stays the same adds nothing, whatever its case' 0 @(& $changedLine "mail $realAddress now" "mail $($realAddress.ToUpperInvariant()) later").Count
    Assert-SelfTestEqual 'one real address in the place of another is found' '1 True' ('{0} {1}' -f @(& $changedLine "mail $realAddress" "mail $otherAddress").Count, [string](@(& $changedLine "mail $realAddress" "mail $otherAddress")[0]).StartsWith('T/c.cs:3  email'))
    Assert-SelfTestEqual 'and so are one person''s folder in the place of another''s, and one default computer name' '1 1' ('{0} {1}' -f @(& $changedLine ('C:\Users\' + $realUser + '\x') ('C:\Users\' + $realUser + 'son\x')).Count, @(& $changedLine ('DESKTOP-' + 'AB12CD3') ('DESKTOP-' + 'EF45GH6')).Count)
    $msg = "Fix the zebrafinch thing`n`nCo-Authored-By: Claude <noreply$($at)anthropic.com>`n# ------------------------ >8 ------------------------`n+ lorem ipsum"
    Assert-SelfTestEqual 'a message is cut at the scissors line' $false ((Get-MessageText $msg).Contains('lorem'))
    $messageFindings = @(Get-MessageFindings (Get-MessageText $msg) $catalog '(commit message)')
    Assert-SelfTestEqual 'and its identifiers are found, the trailer''s address is not' '1 True' "$($messageFindings.Count) $($messageFindings[0].StartsWith('(commit message):1  pdx1 - '))"
    $push = "refs/heads/master 1234567890123456789012345678901234567890 refs/heads/master abcdefabcdefabcdefabcdefabcdefabcdefabcd`nrefs/heads/gone 0000000000000000000000000000000000000000 refs/heads/gone 1111111111111111111111111111111111111111`n"
    $refs = @(ConvertFrom-PrePushInput $push)
    Assert-SelfTestEqual 'a push is its refs, deletions left out' '1 refs/heads/master 1234567890123456789012345678901234567890' ("$($refs.Count) $($refs[0].LocalRef) $($refs[0].LocalOid)")
    Assert-SelfTestEqual 'an argument with a space is quoted for git' 'log "a b" "c\"d"' (ConvertTo-ArgumentString @('log', 'a b', 'c"d'))

    Write-Host ''
    Write-Host '== the committed baseline, and the private list as this run has it =='
    $repoRoot = $RepoRoot
    $listOk = $true
    try { $list = Read-CommittedList $ListPath } catch { $listOk = $false; Assert-SelfTestEqual "personal-data.json reads: $($_.Exception.Message)" $true $false }
    $fingerprint = New-Item -ItemType File -Force -Path (Join-Path ([System.IO.Path]::GetTempPath()) ('oai-pd-' + [guid]::NewGuid().ToString('N') + '.json'))
    try {
        [System.IO.File]::WriteAllText($fingerprint.FullName, '{ "identifiers": [ { "id": "x", "sha256": "00" } ], "baseline": [] }')
        $refused = $false
        try { [void](Read-CommittedList $fingerprint.FullName) } catch { $refused = $true }
        Assert-SelfTestEqual 'a committed list that carries an identifier hash is refused' $true $refused
    }
    finally { Remove-Item -LiteralPath $fingerprint.FullName -Force }
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-pd-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Force -Path (Join-Path $scratch 'D'), (Join-Path $scratch 'obj') | Out-Null
    try {
        $listFile = Join-Path $scratch 'obj\list.json'   # where the tree check below does not look
        foreach ($case in @(
                @('a list with no identifier in it', '{ "identifiers": [] }', 'it has no row under "identifiers"'),
                @('a list under another name', '{ "identifier": [ { "id": "a", "value": "zebrafinch" } ] }', 'it has no row under "identifiers"'),
                @('a row with no value', '{ "identifiers": [ { "id": "a", "value": "zebrafinch" }, { "id": "b", "valeu": "zebrafinch" } ] }', 'row 2 of 2 has no value with a letter or a digit in it'),
                @('a row whose value is punctuation', '{ "identifiers": [ { "id": "a", "value": " - " } ] }', 'row 1 of 1 has no value with a letter or a digit in it'),
                @('a list that is no JSON, whose text is not printed', '{ "identifiers": [ { "id": "a", "value": "zebrafinch" ] }', 'it is not JSON'))) {
            [System.IO.File]::WriteAllText($listFile, $case[1])
            $said = 'read'
            try { [void](Read-PrivateList $listFile) } catch { $said = $_.Exception.Message }
            Assert-SelfTestEqual "refused: $($case[0])" $case[2] $said
        }
        [System.IO.File]::WriteAllText($listFile, '{ "identifiers": [ { "id": "a", "value": "zebrafinch" }, { "id": "b", "value": "lorem ipsum" } ] }')
        Assert-SelfTestEqual 'a list whose every row has a value is read' 'a b' (@(Read-PrivateList $listFile | ForEach-Object { $_.Id }) -join ' ')

        foreach ($file in @(@('D\zebrafinch-notes.md', 'lorem ipsum'), @("D\$realAddress.txt", 'nothing personal'), @("D\$defaultPc.png", 'a picture'), @('.gitignore', ($KeyFileIgnoreRules -join "`n")))) {
            [System.IO.File]::WriteAllText((Join-Path $scratch $file[0]), $file[1])
        }
        $tree = Invoke-TreeCheck $scratch $catalog @([pscustomobject]@{ path = 'D/zebrafinch-old.md'; rule = 'pdx1'; count = 1 }, [pscustomobject]@{ path = 'D/zebrafinch-notes.md'; rule = 'pdx2'; count = 2 }) $false
        Assert-SelfTestEqual 'the tree check reads every file''s name as well, a picture''s too' 'email machine-name pdx1' (@($tree.Failures | ForEach-Object { [regex]::Match($_, 'pdx\d|email|machine-name').Value } | Sort-Object) -join ' ')
        Assert-SelfTestEqual 'and prints no name with a value in it: in no finding, no notice and no report' '3 2 1 False' ('{0} {1} {2} {3}' -f $tree.Failures.Count, $tree.Notices.Count, $tree.Report.Count, ((ConvertTo-Json @($tree.Failures, $tree.Notices, $tree.Report) -Depth 5) -match ('zebrafinch|zqx' + 'corp|AB12' + 'CD3')))
        & {
            # Git lists the tracked files and fails on the others: the folder is walked, which finds them.
            function Invoke-Git([string[]] $Arguments, [string] $WorkingDirectory, [string] $InputText) {
                if ($Arguments -contains '--others') { return [pscustomobject]@{ ExitCode = 128; Out = ''; Err = 'fatal' } }
                return [pscustomobject]@{ ExitCode = 0; Out = ".gitignore`0"; Err = '' }
            }
            Assert-SelfTestEqual 'tracked files alone are git''s listing' 1 @((Get-TreeFiles $scratch $false).Files).Count
            Assert-SelfTestEqual 'and the untracked ones are read although git fails to list them' $true ((Get-TreeFiles $scratch $true).Files -contains 'D/zebrafinch-notes.md')
        }

        $message = Join-Path $scratch 'message.txt'
        [System.IO.File]::WriteAllText($message, 'Nothing personal')
        $shell = (Get-Process -Id $PID).Path
        $said = @(Invoke-NativeCommand { & $shell -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Hook commit-msg -RepoRoot $scratch $message 2>&1 }) -join ' '
        Assert-SelfTestEqual 'a hook without the private list passes a clean message, and says what it left out' '0 True' "$LASTEXITCODE $($said.Contains('only the generic shapes'))"
        $said = @(Invoke-NativeCommand { & $shell -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -RepoRoot $scratch 2>&1 }) -join ' '
        Assert-SelfTestEqual 'and the tree check is not checked' '3 True' "$LASTEXITCODE $($said.Contains('NOT CHECKED'))"
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force }
    if ($listOk) {
        Assert-SelfTestEqual 'personal-data.json reads, and carries no identifier' $true $true
        $privatePath = Resolve-PrivateListPath $repoRoot
        $private = @()
        if ($privatePath) { $private = @(Read-PrivateList $privatePath) }
        $ids = @{}
        foreach ($p in $private) { $ids[$p.Id] = $true }
        $generic = @('email', 'user-path', 'private-key', 'machine-name')
        Assert-SelfTestEqual 'every baseline entry names a known rule' '' (@($list.Baseline | Where-Object { $generic -notcontains [string]$_.rule -and -not ([string]$_.rule -match '^[a-z][a-z0-9-]{1,30}$') } | ForEach-Object { "$($_.path) $($_.rule)" }) -join ' ')
        Assert-SelfTestEqual 'and a count above zero' '' (@($list.Baseline | Where-Object { [int]$_.count -lt 1 } | ForEach-Object { "$($_.path) $($_.rule)" }) -join ' ')

        Write-Host ''
        Write-Host '== this commit''s own files, against the private list and the baseline =='
        $vm = Get-CurrentMachine
        $realCatalog = New-Catalog $private (Get-MachineEntries $vm.UserName $vm.ComputerName $vm.UserSid)
        $baseline = @($list.Baseline)
        if (-not $privatePath) {
            # Without the list the known identifiers cannot be checked: hold the tree to the generic shapes
            # alone, and say so where the run's log and its summary read it.
            Write-Host '  NOT CHECKED: the known identifiers - no private list was staged for this run (Testbed/host/Invoke-TestsOnBuildVm.ps1)'
            $baseline = @($baseline | Where-Object { $generic -contains [string]$_.rule })
        }
        else {
            Write-Host "  identifiers: $($private.Count) from the staged private list"
            Assert-SelfTestEqual 'every baseline entry for an identifier names one on the private list' '' (@($list.Baseline | Where-Object { $generic -notcontains [string]$_.rule -and -not $ids.ContainsKey([string]$_.rule) } | ForEach-Object { "$($_.path) $($_.rule)" }) -join ' ')
        }
        $result = Invoke-TreeCheck $repoRoot $realCatalog $baseline $false
        Write-Host "  read $($result.Scanned) text files of $($result.Files), by $($result.Source)"
        Assert-SelfTestEqual 'it read the tree' $true ($result.Scanned -gt 100)
        foreach ($n in $result.Notices) { Write-Host "  NOTE $n" }
        Assert-SelfTestEqual 'no personal data beyond the baseline' '' ($result.Failures -join ' | ')
        $script:PrivateListState = 'identifiers NOT checked: no private list'
        if ($privatePath) { $script:PrivateListState = "identifiers checked against the private list ($($private.Count))" }
    }

    return (Complete-SelfTest -Note $script:PrivateListState)
}

# ---------------------------------------------------------------------------------------------
# Modes.
# ---------------------------------------------------------------------------------------------

if ($SelfTest) {
    if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }
    exit (Invoke-SelfTest)
}

Initialize-Matcher

if ($Hook) {
    if (-not $PSBoundParameters.ContainsKey('RepoRoot')) {
        $top = Invoke-Git -Arguments @('rev-parse', '--show-toplevel') -WorkingDirectory (Get-Location).ProviderPath
        if ($null -eq $top -or $top.ExitCode -ne 0) { Write-Host "personal-data hook: git did not say where the working tree is - not checked."; exit $ExitNotChecked }
        $RepoRoot = $top.Out.Trim()
    }
}
elseif (-not $PSBoundParameters.ContainsKey('RepoRoot')) {
    $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
}

try { $committed = Read-CommittedList $ListPath }
catch { Write-Host "REFUSED: $($_.Exception.Message)"; exit $ExitRefused }

$privatePath = Resolve-PrivateListPath $RepoRoot
$private = @()
if ($privatePath) {
    try { $private = @(Read-PrivateList $privatePath) }
    catch { Write-Host "REFUSED: the private list $privatePath does not read: $($_.Exception.Message)"; exit $ExitRefused }
}
$machine = Get-CurrentMachine
$catalog = New-Catalog $private (Get-MachineEntries $machine.UserName $machine.ComputerName $machine.UserSid)

if ($Hook) {
    $label = "personal-data $Hook"
    $failures = @()
    if ($Hook -eq 'commit-msg') {
        if ($HookArguments.Count -lt 1 -or -not (Test-Path -LiteralPath $HookArguments[0] -PathType Leaf)) { Write-Host "${label}: no message file - not checked."; exit $ExitNotChecked }
        $text = [System.IO.File]::ReadAllText($HookArguments[0])
        $failures = @(Get-MessageFindings (Get-MessageText $text) $catalog '(commit message)')
    }
    elseif ($Hook -eq 'pre-commit') {
        $d = Invoke-Git -Arguments @('diff', '--cached', '-U3', '--no-color', '--no-ext-diff', '-M', '--diff-filter=ACDMRT') -WorkingDirectory $RepoRoot
        if ($null -eq $d -or $d.ExitCode -ne 0) { Write-Host "${label}: git diff --cached failed - not checked."; exit $ExitNotChecked }
        $failures = @(Get-DiffFindings (ConvertFrom-UnifiedDiff $d.Out) $catalog)
    }
    else {
        $remote = ''
        if ($HookArguments.Count -ge 1) { $remote = $HookArguments[0] }
        $stdinText = [Console]::In.ReadToEnd()
        foreach ($ref in @(ConvertFrom-PrePushInput $stdinText)) {
            $refLabel = Get-PathLabel $ref.LocalRef (Find-PersonalData $ref.LocalRef '' $catalog)
            $kind = Invoke-Git -Arguments @('cat-file', '-t', $ref.LocalOid) -WorkingDirectory $RepoRoot
            if ($null -eq $kind -or $kind.ExitCode -ne 0) { Write-Host "${label}: git cat-file failed on $refLabel - not checked."; exit $ExitNotChecked }
            if ($kind.Out.Trim() -eq 'tag') {
                $tag = Invoke-Git -Arguments @('cat-file', 'tag', $ref.LocalOid) -WorkingDirectory $RepoRoot
                $body = ''
                $blank = $tag.Out.IndexOf("`n`n")
                if ($blank -ge 0) { $body = $tag.Out.Substring($blank + 2) }
                $failures += @(Get-MessageFindings $body $catalog "(tag $refLabel)")
            }
            $exclude = @('--not', '--remotes')
            if ($remote -and $remote -notmatch '[:/\\]') { $exclude = @('--not', "--remotes=$remote") }
            $list = Invoke-Git -Arguments (@('rev-list', "$($ref.LocalOid)^{}") + $exclude) -WorkingDirectory $RepoRoot
            if ($null -eq $list -or $list.ExitCode -ne 0) { Write-Host "${label}: git rev-list failed on $refLabel - not checked."; exit $ExitNotChecked }
            $commits = @($list.Out -split "`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            if ($commits.Count -eq 0) { continue }
            $marker = 'OUTLOOKAI-PD-COMMIT '
            $log = Invoke-Git -Arguments @('log', '--no-walk=unsorted', '--stdin', '-p', '-U3', '--no-color', '--no-ext-diff', '-M', '--diff-merges=first-parent', "--format=$marker%H%n%B") -WorkingDirectory $RepoRoot -InputText (($commits -join "`n") + "`n")
            if ($null -eq $log -or $log.ExitCode -ne 0) { Write-Host "${label}: git log failed on $refLabel - not checked."; exit $ExitNotChecked }
            $chunks = @($log.Out -split "(?m)^$marker")
            foreach ($chunk in $chunks) {
                if (-not $chunk.Trim()) { continue }
                $nl = $chunk.IndexOf("`n")
                $sha = $chunk.Substring(0, $nl).Trim()
                $rest = $chunk.Substring($nl + 1)
                $diffAt = $rest.IndexOf("`ndiff --git ")
                $message = $rest
                $diffText = ''
                if ($rest.StartsWith('diff --git ')) { $message = ''; $diffText = $rest }
                elseif ($diffAt -ge 0) { $message = $rest.Substring(0, $diffAt); $diffText = $rest.Substring($diffAt + 1) }
                $short = $sha.Substring(0, [Math]::Min(10, $sha.Length))
                $failures += @(Get-MessageFindings $message $catalog "(message of $short)")
                foreach ($x in @(Get-DiffFindings (ConvertFrom-UnifiedDiff $diffText) $catalog)) { $failures += "$short $x" }
            }
        }
    }
    if (-not $privatePath) { Write-Host "${label}: NOTE no private list under $PrivateListRelative here or in the main checkout: only the generic shapes and this machine's names were checked." }
    if ($failures.Count -eq 0) { exit $ExitClean }
    Write-Host ''
    Write-Host "${label}: REFUSED - this would publish personal data (AGENTS.md, Personal data):"
    foreach ($x in $failures) { Write-Host "  $x" }
    Write-Host ''
    Write-Host '  Write a placeholder instead: a reserved domain (example.com, *.invalid, *.test), <user>, or the'
    Write-Host '  placeholder the private list names for that identifier. The value itself belongs only in'
    Write-Host "  $PrivateListRelative. Never bypass this with --no-verify."
    exit $ExitFound
}

# The tree.
Write-Host "Checking that no personal data has reached $RepoRoot"
if (-not $privatePath) {
    Write-Host "PERSONAL DATA NOT CHECKED - no private list at $PrivateListRelative under $RepoRoot or the main checkout. The known identifiers live there only; without it this check cannot say the tree is clean."
    exit $ExitNotChecked
}
$sourceNote = "the private list ($($private.Count))"
Write-Host "  identifiers: $(@($catalog.Entries).Count) from $sourceNote and this machine's names; generic shapes: e-mail, profile paths, private keys, key files, default computer names"
$result = Invoke-TreeCheck $RepoRoot $catalog $committed.Baseline ([bool]$IncludeWorkingTree)
if ($ReportPath) {
    $dir = Split-Path -Parent $ReportPath
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $json = ConvertTo-Json -InputObject @($result.Report) -Depth 5
    [System.IO.File]::WriteAllText($ReportPath, $json, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "  report: $ReportPath"
}
Write-Host "  read $($result.Scanned) text files of $($result.Files), by $($result.Source)"
foreach ($n in $result.Notices) { Write-Host "  NOTE $n" }
Write-Host ''
if ($result.Scanned -eq 0) {
    Write-Host 'PERSONAL DATA - read no file at all, which cannot be right: this check has switched itself off.'
    exit $ExitNotChecked
}
if ($result.Failures.Count -gt 0) {
    foreach ($f in $result.Failures) { Write-Host "PERSONAL DATA - $f" }
    Write-Host "$($result.Failures.Count) finding(s) of personal data beyond the baseline. Replace each with a placeholder (AGENTS.md, Personal data); the values belong only in $PrivateListRelative."
    exit $ExitFound
}
Write-Host "No personal data beyond the baseline in $($result.Scanned) files."
exit $ExitClean
