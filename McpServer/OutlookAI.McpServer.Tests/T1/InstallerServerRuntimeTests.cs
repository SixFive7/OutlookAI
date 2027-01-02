// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup's part in the mail server's own .NET runtime, read out of <c>Installer.iss</c>, whose Pascal runs nowhere in this
/// suite: it runs the helper at every install and every silent update, without administrator rights, reads the helper's exit
/// codes as the helper writes them, and its uninstaller deletes exactly what the helper made.
/// <see cref="PrivateRuntimeTests"/> tests the helper itself.
/// </summary>
public sealed class InstallerServerRuntimeTests
{
    [Fact]
    public void SetupRunsTheHelperOnEveryInstallAndEverySilentUpdate()
    {
        string iss = InstallerScript.Text();
        string steps = InstallerScript.Routine(iss, "procedure", "CurStepChanged");

        // After the block for an install by hand, so a silent update runs it too: the call has the indentation of the ssPostInstall
        // block itself.
        Assert.Matches(@"(?m)^    SetUpServerRuntime;\r?$", steps);
        int interactive = steps.IndexOf("if not WizardSilent then", StringComparison.Ordinal);
        int interactiveEnd = steps.IndexOf("\n    end;", interactive, StringComparison.Ordinal);
        Assert.True(interactive > 0 && interactiveEnd > interactive, "CurStepChanged's interactive block was not found");
        Assert.True(steps.IndexOf("SetUpServerRuntime;", StringComparison.Ordinal) > interactiveEnd,
            "SetUpServerRuntime runs inside the interactive-only block, so a silent update would never set the runtime up");
    }

    [Fact]
    public void TheHelperRunsAsTheUser_FromTheFolderTheReleasePublishesItTo()
    {
        string routine = InstallerScript.Routine(InstallerScript.Text(), "procedure", "SetUpServerRuntime");

        Assert.Contains("ExpandConstant('{app}\\RuntimeSetup\\OutlookAI.RuntimeSetup.exe')", routine, StringComparison.Ordinal);
        Assert.Contains("RunHelper(Helper, '--from \"' + AddBackslash(ExpandConstant('{src}')) + '.\"', @ShowHelperLine)", routine, StringComparison.Ordinal);
        string run = InstallerScript.Routine(InstallerScript.Text(), "function", "RunHelper");
        Assert.Contains("ExecAndLogOutput(Helper, Parameters, '', SW_HIDE, ewWaitUntilTerminated, Result, OnLine)", run, StringComparison.Ordinal);
        // That runs it with setup's own rights; nothing here asks Windows for more.
        foreach (string code in new[] { routine, run })
        {
            Assert.DoesNotContain("runas", code, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("ShellExec", code, StringComparison.Ordinal);
        }
    }

    /// <summary>
    /// The updater runs setup with /SILENT, which shows the window with the bar and makes WizardSilent true. So the text must not
    /// depend on WizardSilent.
    /// </summary>
    [Fact]
    public void WhatSetupWaitsForStandsAboveTheBar_InASilentUpdateToo()
    {
        string iss = InstallerScript.Text();
        string show = InstallerScript.Routine(iss, "procedure", "ShowHelperLine");
        string runtime = InstallerScript.Routine(iss, "procedure", "SetUpServerRuntime");
        string clients = InstallerScript.Routine(iss, "procedure", "ReconcileClients");

        Assert.Contains("WizardForm.StatusLabel.Caption := S;", show, StringComparison.Ordinal);
        Assert.Matches(@"(?m)^  WizardForm\.StatusLabel\.Caption := '", runtime);
        Assert.Matches(@"(?m)^  WizardForm\.StatusLabel\.Caption := '", clients);
        Assert.DoesNotContain("WizardSilent", clients, StringComparison.Ordinal);
    }

    /// <summary>The add-in starts the helper too, and it can outlive the Outlook an update waits for: setup could not replace its file.</summary>
    [Fact]
    public void SetupStopsAHelperTheAddInStarted_WithTheServers()
    {
        string routine = InstallerScript.Routine(InstallerScript.Text(), "procedure", "StopRunningMcpServers");

        Assert.Contains("$_.Name -in ''OutlookAI.ComHost.exe'', ''OutlookAI.McpServer.exe'', ''" + RuntimeSetupTool.FileName + "''", routine, StringComparison.Ordinal);
    }

    /// <summary>
    /// Setup shows the helper's own sentence, which is its last line when it says why there is no runtime. A helper that somebody ended
    /// has "Downloading ..." there.
    /// </summary>
    [Fact]
    public void SetupSaysWhatTheHelperSaid_WhenTheExitCodeIsOneOfItsFailures()
    {
        string routine = InstallerScript.Routine(InstallerScript.Text(), "procedure", "SetUpServerRuntime");

        Assert.Contains("if ResultCode = 0 then", routine, StringComparison.Ordinal);
        Assert.Equal(0, (int)PrivateRuntime.ExitCode.Ready);
        Match codes = Regex.Match(routine, @"if \(ResultCode >= (\d+)\) and \(ResultCode <= (\d+)\) and \(HelpersLastLine <> ''\) then\s+Reason := HelpersLastLine\s+else\s+Reason := 'Setting it up failed \(code ' \+ IntToStr\(ResultCode\) \+ '\)\.';");
        Assert.True(codes.Success, "the helper's last line is not what setup says");
        Assert.Equal(
            Enum.GetValues<PrivateRuntime.ExitCode>().Select(c => (int)c).Except([(int)PrivateRuntime.ExitCode.Ready, (int)PrivateRuntime.ExitCode.BadArguments]).Order(),
            Enumerable.Range(int.Parse(codes.Groups[1].Value, CultureInfo.InvariantCulture), 6).TakeWhile(c => c <= int.Parse(codes.Groups[2].Value, CultureInfo.InvariantCulture)));
        Assert.Contains("HelpersLastLine := S;", InstallerScript.Routine(InstallerScript.Text(), "procedure", "ShowHelperLine"), StringComparison.Ordinal);
        Assert.Contains("'The log is ' + LogFile", routine, StringComparison.Ordinal);
    }

    /// <summary>
    /// A version without a text, as a removal of Office's runtime for add-ins that went wrong leaves it, is no runtime. Setup would
    /// install none and say nothing, and the pane would stay away.
    /// </summary>
    [Fact]
    public void AVersionWithoutATextIsNoRuntimeForAddIns()
    {
        string there = InstallerScript.Routine(InstallerScript.Text(), "function", "IsVstoInstalled");

        Assert.Equal(2, Regex.Matches(there, @"\(RegQueryStringValue\(HKLM, '[^']+\\v4R?', 'Version', version\) and \(version <> ''\)\)").Count);
        Assert.Equal(2, Regex.Matches(there, "RegQueryStringValue").Count);
    }

    /// <summary>
    /// Windows looks for a bare name beside the program that asks and in the current folder first, and an installer stands in Downloads.
    /// </summary>
    [Fact]
    public void EveryProgramIsStartedByItsFullPath()
    {
        string iss = InstallerScript.Text();
        string code = Regex.Replace(iss[iss.IndexOf("\n[Code]", StringComparison.Ordinal)..], @"(?m)//.*$", "");

        string[] started = Regex.Matches(code, @"\b(?:Exec|ExecAndLogOutput|ShellExec)\(\s*(?:'runas',\s*)?(?<program>ExpandConstant\('[^']*'\)|[^,]*),").Select(m => m.Groups["program"].Value).ToArray();
        Assert.True(started.Length >= 8, string.Join(" | ", started));
        foreach (string program in started)
            Assert.Matches(@"^(?:ExpandConstant\('\{\w+\}\\[^']+\.exe'\)|TempPath|Helper)$", program);
        foreach (string line in InstallerScript.Section(iss, "UninstallRun"))
            Assert.Matches(@"^Filename: ""\{sys\}\\[^""]+\.exe"";", line);
    }

    /// <summary>
    /// Every update adds its uninstall list to the one that is there. Lines with the same id run once; without one, an uninstall after
    /// forty updates starts the same program forty times.
    /// </summary>
    [Fact]
    public void WhatTheUninstallerRunsHasAnId_SoThatItRunsOnce()
    {
        foreach (string line in InstallerScript.Section(InstallerScript.Text(), "UninstallRun"))
            Assert.Matches(@"; RunOnceId: ""\w+""", line);
    }

    [Fact]
    public void TheUninstallerDeletesTheRuntimeAndWhatOutlookAIWroteForItself_AndNothingOfThePersons()
    {
        const string Own = @"{localappdata}\OutlookAI\";
        string root = Own + ServerDotnetRuntime.FolderName;
        string[] deletes = InstallerScript.Section(InstallerScript.Text(), "UninstallDelete");

        Assert.Equal(
            new[]
            {
                "Type: filesandordirs; Name: \"" + root + "\"",
                "Type: filesandordirs; Name: \"" + Own + PrivateRuntime.WorkFolderPrefix(root) + "*\"",
                "Type: files; Name: \"" + PrivateRuntime.LogPath(root) + "\"",
                // ComposeDocument's folder for the texts of drafts; ClaudeWorkFolder's, which OutlookAI leaves empty.
                "Type: filesandordirs; Name: \"" + Own + "tmp\"",
                "Type: dirifempty; Name: \"" + Own + "claude-work*\"",
                "Type: files; Name: \"" + Own + OutlookSessionRegistry.FileName + "\"",
                // What stands in people's address books, which OutlookAI itself deletes after ContactCopies.KeptDays.
                "Type: filesandordirs; Name: \"" + Own + Path.GetFileName(ContactCopyFolder.Root) + "\"",
                // What a setup that was ended by force left of its own folders, and the installer that a refused update left
                // (InstallerKeepsThePreviousVersionTests).
                "Type: filesandordirs; Name: \"{app}.previous\"",
                "Type: filesandordirs; Name: \"{app}.unwanted\"",
                "Type: files; Name: \"{app}.update.exe\"",
            },
            deletes);
    }

    [Fact]
    public void TheManualDownloadIsOfTheServersOwnDotnet()
    {
        Assert.Equal(
            "https://dotnet.microsoft.com/download/dotnet/" + ServerDotnetRuntime.Major + ".0",
            InstallerScript.Define(InstallerScript.Text(), "ServerRuntimeManualUrl"));
    }
}
