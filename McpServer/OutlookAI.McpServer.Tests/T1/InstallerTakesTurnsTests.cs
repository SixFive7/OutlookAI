// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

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
    /// One name says that setup or the uninstaller is at work. Otherwise an update could start beside an uninstall, give the
    /// settings key its name back just before the uninstaller deletes it, and lose everything.
    /// </summary>
    [Fact]
    public void SetupAndTheUninstallerHoldOneName_AndNeitherStartsWhileTheOtherHasIt()
    {
        string iss = InstallerScript.Text();
        string uninstall = InstallerScript.Routine(iss, "function", "InitializeUninstall");
        string name = Regex.Escape("('{#SetupSetting(\"SetupMutex\")}')");

        // Inno Setup's own directive makes the name. It looks for it too, but its box waits for an answer in an update by itself
        // as well, so setup looks first: such an update ends, and a person is told what is going on.
        Assert.Matches(@"(?s)while Result and CheckForMutexes" + name + @" do\s+if WizardSilent then\s+begin\s+Log\([^)]*\);\s+Result := False;\s+end\s+else\s+Result := MsgBox\(.*MB_RETRYCANCEL\) = IDRETRY;", InstallerScript.Routine(iss, "function", "InitializeSetup"));
        Assert.Contains("SetupMutex=" + InstallerRunning.MutexName, InstallerScript.Section(iss, "Setup"));
        Assert.Matches(@"Result := not CheckForMutexes" + name + @";\s+if Result then\s+CreateMutex" + name, uninstall);
        Assert.Matches(@"if not UninstallSilent then\s+MsgBox\(", uninstall);
    }

    /// <summary>
    /// v3.1.0.325's updater waits for Outlook to close and then only looks whether OutlookAI is there, so its setup can come after a
    /// later one that a person ran by hand. By hand anybody can go back, and a script that says so with /SUPPRESSMSGBOXES.
    /// </summary>
    [Fact]
    public void AnUpdateByItselfNeverReplacesALaterVersion()
    {
        string iss = InstallerScript.Text();
        string later = InstallerScript.Routine(iss, "function", "ALaterVersionIsThere");

        Assert.Matches(@"(?s)MB_RETRYCANCEL\) = IDRETRY;.*if Result and IsTheUpdaters and ALaterVersionIsThere then\s+begin\s+Log\([^)]*\);\s+Result := False;\s+end;", InstallerScript.Routine(iss, "function", "InitializeSetup"));
        Assert.Contains("Result := WizardSilent and (Pos('/SUPPRESSMSGBOXES', Uppercase(GetCmdTail)) = 0);", InstallerScript.Routine(iss, "function", "IsTheUpdaters"), StringComparison.Ordinal);
        Assert.DoesNotContain("SUPPRESSMSGBOXES", SourceText.Lines(SourceText.OfType("McpServer/OutlookAI.Core.AddIn/UpdateInstaller")).Single(l => l.Contains("string Arguments =", StringComparison.Ordinal)), StringComparison.Ordinal);
        Match key = Regex.Match(later, @"RegQueryStringValue\(HKCU, ExpandConstant\('(?<before>[^']*)\{#SetupSetting\(""AppId""\)\}(?<after>[^']*)'\), 'DisplayVersion', Installed\)");
        // Inno Setup writes an opening brace as two.
        string id = InstallerScript.Section(iss, "Setup").Single(l => l.StartsWith("AppId=", StringComparison.Ordinal))["AppId={".Length..];
        Assert.Equal(UpdateInstaller.UninstallKey, key.Groups["before"].Value + id + key.Groups["after"].Value);
        Assert.Contains("StrToVersion(Installed, There) and StrToVersion('{#MyAppVersion}', This) and (ComparePackedVersion(There, This) > 0);", later, StringComparison.Ordinal);
    }

    /// <summary>
    /// With an AI chat open, Inno Setup would stop an install by hand at a page that names OutlookAI.McpServer and
    /// OutlookAI.ComHost and asks whether to close them. Setup ends those two by itself, and no other program has its files open.
    /// </summary>
    [Fact]
    public void InnoSetupClosesNoProgramOfItsOwnAccord()
    {
        Assert.Contains("CloseApplications=no", InstallerScript.Section(InstallerScript.Text(), "Setup"));
    }

    /// <summary>
    /// Outlook runs the add-in from copies elsewhere, so setup and the uninstaller do their work beside an open one, which goes
    /// on with the version it has loaded. Without a word about it, an update by hand looks as if it did nothing. Setup's page
    /// grows with the text, or its last lines would fall off.
    /// </summary>
    [Fact]
    public void WithOutlookOpenBothSayThatItGoesOnAsItWas()
    {
        string iss = InstallerScript.Text();

        Assert.Matches(
            @"(?s)if FindWindowByClassName\('rctrl_renwnd32'\) <> 0 then\s+First := First \+ 'Outlook is open\. Close it and open it again afterwards: .*WizardForm\.ReadyLabel\.Caption := First \+ WizardForm\.ReadyLabel\.Caption;\s+WizardForm\.AdjustLabelHeight\(WizardForm\.ReadyLabel\);",
            InstallerScript.Routine(iss, "procedure", "CurPageChanged"));
        Assert.Contains("UninstalledAll=%1 was successfully removed from your computer.%n%nAn Outlook that is open keeps it until you close that Outlook.", InstallerScript.Section(iss, "Messages"));
    }

    /// <summary>
    /// What was in use goes at the next sign-in, which needs no administrator. OutlookAI can be installed again
    /// before that, so the command never names its own folder.
    /// </summary>
    [Fact]
    public void WhatAnUninstallFoundInUseGoesAtTheNextSignIn_AndNeverAnOutlookAIInstalledSince()
    {
        string iss = InstallerScript.Text();
        string clear = InstallerScript.Routine(iss, "procedure", "ClearUpAfterUninstall");
        string later = InstallerScript.Routine(iss, "procedure", "DeleteUnwantedAtNextSignIn");
        string held = InstallerScript.Routine(iss, "procedure", "MoveHeldFiles");

        Assert.Contains(@"AtNextSignIn = 'Software\Microsoft\Windows\CurrentVersion\RunOnce';", iss, StringComparison.Ordinal);
        Assert.Contains("RegWriteStringValue(HKCU, AtNextSignIn, AtNextSignInName, ExpandConstant('{sys}\\rundll32.exe') + ' advpack.dll,DelNodeRunDLL32 \"' + UnwantedFolder + '\"')", later, StringComparison.Ordinal);
        // Of {app} only empty folders go, each on the way back out of it: the person's own files stay. Inno Setup's DelTree looks
        // into no folder when it may not delete files, so it would leave the empty ones.
        Assert.Contains("MoveHeldFiles(ExpandConstant('{app}'));", clear, StringComparison.Ordinal);
        Assert.Matches(@"finally\s+FindClose\(Found\);\s+end;\s+RemoveDir\(Folder\);\s+end;", held);
        Assert.DoesNotMatch(@"DelTree\([^)]*, True, False, True\)", iss);
        // A mail server that an app started which runs as administrator holds its runtime too.
        Assert.Matches(@"(?s)Runtime := ExpandConstant\('\{localappdata\}\\OutlookAI\\dotnet'\);.*MoveHeldFiles\(Runtime\);\s+DelTree\(Runtime, True, True, True\);\s+DeleteUnwantedAtNextSignIn;", clear);
        // A document that is open there is somebody's own, whatever its folder.
        Assert.Contains("if IsProgram(Found.Name) and IsHeld(Path) and RenameFile(Path, UnwantedPlace) then", held, StringComparison.Ordinal);
        Assert.Contains("Result := (CompareText(ExtractFileExt(FileName), '.dll') = 0) or (CompareText(ExtractFileExt(FileName), '.exe') = 0);", InstallerScript.Routine(iss, "function", "IsProgram"), StringComparison.Ordinal);
        Assert.Matches(@"FILE_ATTRIBUTE_DIRECTORY <> 0 then\s+begin\s+if \(Found\.Name <> '\.'\) and \(Found\.Name <> '\.\.'\) then\s+MoveHeldFiles\(Path\);", held);
        // What the uninstaller says then, by hand: Inno Setup's own words tell the person to delete the rest.
        Assert.Contains("UninstalledMost=%1 was removed from your computer.%n%nA program still uses some of its files. Windows deletes those the next time you sign in.%n%nAn Outlook that is open keeps %1 until you close that Outlook.", InstallerScript.Section(iss, "Messages"));
        // A setup that clears the folder itself takes the command back.
        Assert.Matches(@"if DelTree\(UnwantedFolder, True, True, True\) then\s+RegDeleteValue\(HKCU, AtNextSignIn, AtNextSignInName\)", InstallerScript.Routine(iss, "procedure", "DeleteUnwanted"));
    }

    /// <summary>
    /// An AI app that starts its server while files are being replaced would run on part of them. So the old program goes with
    /// its folder, and the new one is laid down after everything else.
    /// </summary>
    [Fact]
    public void NoServerStartsWhileItsFilesAreReplaced_BecauseItsProgramIsNotThere()
    {
        string iss = InstallerScript.Text();

        string[] files = InstallerScript.Section(iss, "Files").Where(l => l.Contains("DestDir:", StringComparison.Ordinal)).ToArray();
        Assert.Contains("Excludes: \"" + ServerFile + "\"", files[0], StringComparison.Ordinal);
        Assert.StartsWith("Source: \"publish" + ServerFile + "\"; DestDir: \"{app}\\McpServer\";", files[^1], StringComparison.Ordinal);

        // One that an AI app started after setup had stopped the others is stopped too.
        Assert.Matches(@"IsHeld\(Source \+ '" + Regex.Escape(ServerFile) + @"'\) then\s+StopRunningMcpServers;\s+Result := RenameFile\(Source, Target\);", InstallerScript.Routine(iss, "function", "MoveFolder"));

        // An uninstall lays nothing down, so it takes the program itself, and again when a server was started in between.
        string take = InstallerScript.Routine(iss, "procedure", "TakeMailServerAway");
        Assert.Contains("Server := ExpandConstant('{app}" + ServerFile + "');", take, StringComparison.Ordinal);
        Assert.Matches(@"for Round := 1 to 2 do\s+begin\s+StopRunningMcpServers;\s+if \(not FileExists\(Server\)\) or DeleteFile\(Server\) then\s+exit;", take);
    }

    /// <summary>
    /// PowerShell ends a text at an apostrophe, and takes the typographic ones, U+2018 to U+201B, for the same character. With
    /// one in the user's folder no server would be stopped at all.
    /// </summary>
    [Fact]
    public void AnApostropheInTheUsersFolderStopsTheServersToo()
    {
        string iss = InstallerScript.Text();

        Assert.Matches(
            @"StringChangeEx\(Text, #39, #39#39, True\);\s+for Quote := \$2018 to \$201B do\s+StringChangeEx\(Text, Chr\(Quote\), Chr\(Quote\) \+ Chr\(Quote\), True\);\s+Result := #39 \+ Text \+ #39;",
            InstallerScript.Routine(iss, "function", "ForPowerShell"));
        string stop = InstallerScript.Routine(iss, "procedure", "StopRunningMcpServers");
        Assert.Contains(".StartsWith(' + ForPowerShell(AppDir) + ', '", stop, StringComparison.Ordinal);
        // Up to the end of the folder's name: a server in a folder beside it, such as Setup-dev, runs on.
        Assert.Contains("AppDir := AddBackslash(ExpandConstant('{app}'));", stop, StringComparison.Ordinal);
        // The only PowerShell command that setup makes.
        Assert.Single(Regex.Matches(iss, @"Exec\(ExpandConstant\('\{sys\}\\WindowsPowerShell\\v1\.0\\powershell\.exe'\)"));
    }

    /// <summary>
    /// With a RegisterAI still at work an uninstall would leave its file and two folders, and an update would end it in the
    /// middle of a write in an AI app's configuration.
    /// </summary>
    [Fact]
    public void ARegisterAIThatStillRunsIsWaitedFor()
    {
        string iss = InstallerScript.Text();
        string wait = InstallerScript.Routine(iss, "procedure", "WaitForRegisterAi");
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromClients");

        Assert.Contains(@"ExpandConstant('{app}\" + RegisterAiTool.FolderName + @"\" + RegisterAiTool.FileName + "')", wait, StringComparison.Ordinal);
        int seconds = int.Parse(Regex.Match(wait, @"for Second := 1 to (\d+) do").Groups[1].Value, CultureInfo.InvariantCulture);
        Assert.True(TimeSpan.FromSeconds(seconds) > McpClientRegistrar.RunWait, "OutlookAI's own programs give it as long");
        // Inno Setup's step before the first change.
        Assert.Contains("WaitForRegisterAi;", InstallerScript.Routine(iss, "function", "PrepareToInstall"), StringComparison.Ordinal);
        Assert.True(unregister.IndexOf("WaitForRegisterAi;", StringComparison.Ordinal) > unregister.IndexOf("RunClientsPass(", StringComparison.Ordinal));
    }

    /// <summary>
    /// Values that v3.1.0.325 wrote under Mcp. Nothing reads them, and they would show for good how things stood before the
    /// update.
    /// </summary>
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
        Assert.Contains(InstallerScript.Section(InstallerScript.Text(), "Messages"), label => label.StartsWith(
            "ReadyLabel2b=OutlookAI registers its mail server in the AI apps on this PC and lets them use its tools, sending mail included, without asking each time. "
            + "You change both in OutlookAI Settings, under AI apps, and what you chose there stays.%n%n"
            + "When Outlook starts with OutlookAI for the first time, it asks whether to install it, because its publisher cannot be verified. Choose Install.%n%n",
            StringComparison.Ordinal));
    }

    /// <summary>
    /// Run as administrator with another account's password, setup installs for that account. Without this line the person who ran
    /// it would find no OutlookAI in Outlook and not know why.
    /// </summary>
    [Fact]
    public void ThatPageSaysForWhichWindowsUserSetupInstalls()
    {
        Assert.Matches(
            @"if CurPageID <> wpReady then\s+exit;\s+First := 'OutlookAI is installed for the Windows user ' \+ GetUserNameString \+ '\.'",
            InstallerScript.Routine(InstallerScript.Text(), "procedure", "CurPageChanged"));
    }

    /// <summary>
    /// Without its certificate among the trusted publishers Outlook asks the same question, and loads OutlookAI after Install. So
    /// setup says that, and calls it no fault. The release rehearsal's case <c>NoCertificate</c> shows it.
    /// </summary>
    [Fact]
    public void ACertificateThatSetupCannotInstallIsNoFault_AndSetupSaysWhatOutlookDoes()
    {
        string install = InstallerScript.Routine(InstallerScript.Text(), "procedure", "InstallCertificate");

        Assert.Matches(@"Exec\(ExpandConstant\('\{sys\}\\certutil\.exe'\), .*, ResultCode\) and \(ResultCode = 0\) then\s+exit;", install);
        Assert.Matches(@"(?s)if not WizardSilent then\s+MsgBox\('Setup could not add OutlookAI''s certificate.*OutlookAI works without it\. .*it asks whether to install it, as it always does\. Choose Install\.', mbInformation, MB_OK\);", install);
    }
}
