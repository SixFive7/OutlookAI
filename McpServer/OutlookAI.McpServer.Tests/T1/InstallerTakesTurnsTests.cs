using System.Globalization;
using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup, the uninstaller, an AI app's mail server and Outlook at the same moment, and what an update or an uninstall
/// leaves behind: <c>Installer.iss</c>, whose Pascal runs nowhere in this suite. What each of these does on a PC is the
/// release rehearsal's to check (<c>Testbed/host/Invoke-ReleaseRehearsal.ps1</c>); the updater's half is
/// <see cref="UpdateInstallerTests"/>', the add-in's <see cref="ProcessClaimTests"/>'.
/// </summary>
public sealed class InstallerTakesTurnsTests
{
    private const string ServerFile = @"\McpServer\OutlookAI.McpServer.exe";

    /// <summary>
    /// One name says that setup or the uninstaller is at work. An update could start beside an uninstall, give the settings
    /// key its name back just before the uninstaller deleted it, and lose everything.
    /// </summary>
    [Fact]
    public void SetupAndTheUninstallerHoldOneName_AndNeitherStartsWhileTheOtherHasIt()
    {
        string iss = InstallerScript.Text();
        string uninstall = InstallerScript.Routine(iss, "function", "InitializeUninstall");
        string name = Regex.Escape("('{#SetupSetting(\"SetupMutex\")}')");

        // Inno Setup's own directive: it looks for the name, asks for the other to be closed, and makes it.
        Assert.Contains("SetupMutex=" + InstallerRunning.MutexName, InstallerScript.Section(iss, "Setup"));
        Assert.Matches(@"Result := not CheckForMutexes" + name + @";\s+if Result then\s+CreateMutex" + name, uninstall);
        Assert.Matches(@"if not UninstallSilent then\s+MsgBox\(", uninstall);
    }

    /// <summary>
    /// An AI app that started its server between the stop and the copy held files setup was about to replace, and Inno Setup
    /// asked whether to skip them, which leaves a mix of two versions.
    /// </summary>
    [Fact]
    public void NoServerStartsWhileItsFilesAreReplaced_BecauseItsProgramIsNotThere()
    {
        string iss = InstallerScript.Text();
        string stop = InstallerScript.Routine(iss, "procedure", "StopRunningMcpServers");

        Assert.Contains("Server := AppDir + '" + ServerFile + "';", stop, StringComparison.Ordinal);
        Assert.Matches(@"(?s)Exec\('powershell\.exe',.*ResultCode\);\s+if \(not FileExists\(Server\)\) or DeleteFile\(Server\) then\s+exit;", stop);

        // Laid down after everything else that goes into the install folder.
        string[] files = InstallerScript.Section(iss, "Files").Where(l => l.Contains("DestDir:", StringComparison.Ordinal)).ToArray();
        Assert.Contains("Excludes: \"" + ServerFile + "\"", files[0], StringComparison.Ordinal);
        Assert.StartsWith("Source: \"publish" + ServerFile + "\"; DestDir: \"{app}\\McpServer\";", files[^1], StringComparison.Ordinal);
    }

    /// <summary>PowerShell ends a text at an apostrophe, so with one in the user's folder no server was stopped at all.</summary>
    [Fact]
    public void AnApostropheInTheUsersFolderStopsTheServersToo()
    {
        string stop = InstallerScript.Routine(InstallerScript.Text(), "procedure", "StopRunningMcpServers");

        int own = stop.IndexOf("Server := AppDir", StringComparison.Ordinal);
        int doubled = stop.IndexOf("StringChangeEx(AppDir, #39, #39#39, True);", StringComparison.Ordinal);
        int line = stop.IndexOf("' + AppDir + '", StringComparison.Ordinal);
        Assert.True(own > 0 && doubled > own, "the file's own path has the apostrophe once");
        Assert.True(line > doubled, "the line for PowerShell is made with the apostrophe once");
    }

    /// <summary>
    /// With a RegisterAI still at work an uninstall left its file and two folders, and an update ended it in the middle of
    /// a write in an AI app's configuration (measured 2026-12-21).
    /// </summary>
    [Fact]
    public void ARegisterAIThatStillRunsIsWaitedFor_BeforeWindowsEndsItOrItsFileIsLeft()
    {
        string iss = InstallerScript.Text();
        string wait = InstallerScript.Routine(iss, "procedure", "WaitForRegisterAi");
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromClients");

        Assert.Contains(@"ExpandConstant('{app}\" + RegisterAiTool.FolderName + @"\" + RegisterAiTool.FileName + "')", wait, StringComparison.Ordinal);
        int seconds = int.Parse(Regex.Match(wait, @"for Second := 1 to (\d+) do").Groups[1].Value, CultureInfo.InvariantCulture);
        Assert.True(TimeSpan.FromSeconds(seconds) > McpClientRegistrar.RunWait, "OutlookAI's own programs give it as long");
        // PrepareToInstall is what Inno Setup runs before it asks Windows which programs hold the files.
        Assert.Contains("WaitForRegisterAi;", InstallerScript.Routine(iss, "function", "PrepareToInstall"), StringComparison.Ordinal);
        Assert.True(unregister.IndexOf("WaitForRegisterAi;", StringComparison.Ordinal) > unregister.IndexOf("RunClientsPass(", StringComparison.Ordinal));
        // A folder that an uninstall before this one had to leave goes with this one.
        Assert.Contains("Name: \"{app}\"; Flags: uninsalwaysuninstall", InstallerScript.Section(iss, "Dirs"));
    }

    /// <summary>Each version left a folder of 1.6 MB under Application Files, and every file a later one no longer has.</summary>
    [Fact]
    public void AnUpdateClearsTheFoldersOfItsOwnPrograms_AndNothingElse()
    {
        string[] deletes = InstallerScript.Section(InstallerScript.Text(), "InstallDelete");

        Assert.Equal(
            new[] { "Application Files", "McpServer", RuntimeSetupTool.FolderName, RegisterAiTool.FolderName, "package-notices" }
                .Select(folder => "Type: filesandordirs; Name: \"{app}\\" + folder + "\""),
            deletes);
    }

    /// <summary>What v3.1.0.325 noted under Mcp shows how things stood before the update, for good; nothing reads it.</summary>
    [Fact]
    public void WhatAnEarlierReleaseNotedAboutItsRegistrationGoes()
    {
        Assert.Equal(
            new[] { "Status", "Detail", "Command", "ResolvedServerPath", "Healed" }
                .Select(value => "Root: HKCU; Subkey: \"" + AddInServerContract.McpKeyPath + "\"; ValueType: none; ValueName: \"" + value + "\"; Flags: deletevalue dontcreatekey"),
            InstallerScript.Section(InstallerScript.Text(), "Registry").Where(l => l.Contains("deletevalue dontcreatekey", StringComparison.Ordinal)));
    }

    /// <summary>
    /// The one page an install by hand shows says what setup does in other programs, before it does it, and what to answer
    /// when Outlook asks about OutlookAI: the button Outlook marks is "Don't Install", and setup shows no last page.
    /// </summary>
    [Fact]
    public void AnInstallByHandSaysWhatItDoesInTheAiApps_AndWhatOutlookWillAsk_OnThePageBeforeInstall()
    {
        string label = Assert.Single(InstallerScript.Section(InstallerScript.Text(), "Messages"));

        Assert.StartsWith(
            "ReadyLabel2b=OutlookAI registers its mail server in the AI apps on this PC and lets them use its tools, sending mail included, without asking each time. "
            + "You change both in OutlookAI Settings, under AI apps.%n%n"
            + "When Outlook starts with OutlookAI for the first time, it asks whether to install it, because its publisher cannot be verified. Choose Install.%n%n",
            label,
            StringComparison.Ordinal);
    }
}
