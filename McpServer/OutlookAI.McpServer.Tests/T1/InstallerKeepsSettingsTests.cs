using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An uninstall keeps the person's settings, also on a PC that ever had v3.1.0.325. That release's
/// <c>Installer.iss</c> marked the whole of <c>HKCU\Software\OutlookAI</c> for deletion, and an update adds
/// its uninstall list to the one already there, so the mark is carried out at the uninstall of every later
/// version: 81 values before, none after, in the release rehearsal of 2026-12-28. The uninstaller renames
/// the key before the list is carried out and gives it its name back after. Its Pascal runs nowhere in this
/// suite, so these tests hold the order of its steps and the names it uses; the uninstall itself is the
/// release rehearsal's to check (<c>Testbed/host/Invoke-ReleaseRehearsal.ps1</c>).
/// </summary>
public sealed class InstallerKeepsSettingsTests
{
    private static string Constant(string iss, string name)
    {
        Match m = Regex.Match(iss, "^  " + Regex.Escape(name) + " = '([^']*)';\\r?$", RegexOptions.Multiline);
        Assert.True(m.Success, "Installer.iss has no constant " + name);
        return m.Groups[1].Value;
    }

    /// <summary>The routines a step of an event procedure runs, in order, comments left out.</summary>
    private static string[] StepsAt(string routine, string step)
    {
        string code = Regex.Replace(routine, @"//[^\r\n]*", "");
        return Regex.Matches(code, @"if \w+ = " + step + @" then\s+(?:begin\s+(?<run>(?:\w+;\s+)+)end;|(?<run>\w+;))")
            .SelectMany(m => m.Groups["run"].Value.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            .ToArray();
    }

    [Fact]
    public void TheSettingsAreOutOfReachExactlyWhileTheUninstallListIsCarriedOut()
    {
        string iss = InstallerScript.Text();
        string uninstall = InstallerScript.Routine(iss, "procedure", "CurUninstallStepChanged");

        // Inno Setup carries the list out between usUninstall and usPostUninstall. Everything that reads or
        // writes the settings, the AI apps' step among it, comes before they are set aside.
        Assert.Equal(
            new[] { "PutSettingsBack", "RemoveCompromisedTrustEntries", "RemoveCompromisedCertificate", "UnregisterFromClients", "SetSettingsAside", "StopRunningMcpServers" },
            StepsAt(uninstall, "usUninstall"));
        Assert.Equal(new[] { "PutSettingsBack" }, StepsAt(uninstall, "usPostUninstall"));

        // An uninstall that ends in an error skips usPostUninstall, and never DeinitializeUninstall.
        Assert.Contains("PutSettingsBack;", InstallerScript.Routine(iss, "procedure", "DeinitializeUninstall"), StringComparison.Ordinal);
    }

    [Fact]
    public void SetupPutsBackWhatABrokenOffUninstallHadSetAside_BeforeItDoesAnythingElse()
    {
        string steps = InstallerScript.Routine(InstallerScript.Text(), "procedure", "CurStepChanged");

        Assert.Equal(new[] { "PutSettingsBack", "StopRunningMcpServers" }, StepsAt(steps, "ssInstall"));
        Assert.True(
            steps.IndexOf("PutSettingsBack;", StringComparison.Ordinal) < steps.IndexOf("ssPostInstall", StringComparison.Ordinal),
            "the settings come back after a step of setup's that uses them");
    }

    [Fact]
    public void TheNamesAreTheKeyOutlookAIReads_AndOneBesideIt()
    {
        string iss = InstallerScript.Text();
        string settings = Constant(iss, "SettingsKey");
        string kept = Constant(iss, "KeptSettingsKey");

        Assert.Equal(AddInServerContract.AppKeyPath, settings);
        // A rename gives a key another name under the same parent: each name is the last part of its key.
        Assert.Equal(Constant(iss, "SettingsName"), settings[(settings.LastIndexOf('\\') + 1)..]);
        Assert.Equal(Constant(iss, "KeptSettingsName"), kept[(kept.LastIndexOf('\\') + 1)..]);
        Assert.Equal(settings[..settings.LastIndexOf('\\')], kept[..kept.LastIndexOf('\\')]);
        Assert.NotEqual(settings, kept);
    }

    /// <summary>
    /// What setup itself wrote goes; without that the next setup would take a new install for an update. It goes before the
    /// AI apps are done, so that an Outlook start's pass waiting behind the uninstaller's finds no OutlookAI to put back in
    /// them, and it comes back when the uninstall stops at the settings, because the OutlookAI that stays needs it.
    /// </summary>
    [Fact]
    public void SetupsOwnValueGoesBeforeTheAiAppsAreDone_AndComesBackWhenTheUninstallStops()
    {
        string iss = InstallerScript.Text();
        string unregister = InstallerScript.Routine(iss, "procedure", "UnregisterFromClients");
        string aside = InstallerScript.Routine(iss, "procedure", "SetSettingsAside");

        int delete = unregister.IndexOf("RegDeleteValue(HKCU, 'Software\\OutlookAI', '" + AddInServerContract.InstallDirValueName + "');", StringComparison.Ordinal);
        Assert.True(delete > 0 && unregister.IndexOf("RunClientsPass(", StringComparison.Ordinal) > delete, "a pass that waits would register again");
        Assert.Matches(@"RegWriteStringValue\(HKCU, SettingsKey, '" + AddInServerContract.InstallDirValueName + @"', ExpandConstant\('\{app\}'\)\);\s+Abort;", aside);
    }

    /// <summary>With the key still under its name, the uninstall list would delete it: only a person's own yes goes on from there.</summary>
    [Fact]
    public void AnUninstallThatCannotSetTheSettingsAsideStops_UnlessThePersonSaysYes()
    {
        string aside = InstallerScript.Routine(InstallerScript.Text(), "procedure", "SetSettingsAside");

        string refused = aside[aside.IndexOf("if not RenameSettingsKey(", StringComparison.Ordinal)..];
        Assert.Matches(@"(?s)if UninstallSilent or \(MsgBox\(.*mbConfirmation, MB_YESNO or MB_DEFBUTTON2\) <> IDYES\) then\s+begin.*\bAbort;\s+end;\s+end;\s+end;", refused);
    }

    /// <summary>An OutlookAI Settings opened between the two renames writes every default of the tuning into the new key.</summary>
    [Fact]
    public void TuningWrittenWhileTheSettingsWereAwayIsNotPutOverThePersons()
    {
        string back = InstallerScript.Routine(InstallerScript.Text(), "procedure", "PutSettingsBack");

        Match drop = Regex.Match(back, @"if RegKeyExists\(HKCU, KeptSettingsKey \+ '(?<kept>[^']+)'\) then\s+RegDeleteKeyIncludingSubkeys\(HKCU, SettingsKey \+ '(?<live>[^']+)'\);");
        Assert.True(drop.Success && drop.Index < back.IndexOf("reg.exe", StringComparison.Ordinal), "the defaults go over the person's own");
        Assert.Equal(AddInServerContract.TuningKeyPath, AddInServerContract.AppKeyPath + drop.Groups["kept"].Value);
        Assert.Equal(drop.Groups["kept"].Value, drop.Groups["live"].Value);
    }

    [Fact]
    public void NothingIsDeletedBeforeItIsInTheKeyThatIsPutBack()
    {
        string back = InstallerScript.Routine(InstallerScript.Text(), "procedure", "PutSettingsBack");

        int copy = back.IndexOf("'copy \"HKCU\\' + SettingsKey + '\" \"HKCU\\' + KeptSettingsKey + '\" /s /f'", StringComparison.Ordinal);
        int refused = back.IndexOf("if ResultCode <> 0 then", StringComparison.Ordinal);
        int delete = back.IndexOf("RegDeleteKeyIncludingSubkeys(HKCU, SettingsKey)", StringComparison.Ordinal);
        int rename = back.IndexOf("RenameSettingsKey(KeptSettingsKey, SettingsName);", StringComparison.Ordinal);
        Assert.True(copy > 0 && refused > copy && delete > refused && rename > delete, "copy, stop when that failed, delete, rename: in that order");
        Assert.DoesNotContain("RegDeleteKeyIncludingSubkeys(HKCU, KeptSettingsKey)", InstallerScript.Text(), StringComparison.Ordinal);
    }

    /// <summary>
    /// The list stays Inno Setup's own, added to at every update: started anew it would forget the files and
    /// folders only an earlier version installed. And nothing setup writes marks the settings again.
    /// </summary>
    [Fact]
    public void AnUpdateAddsToTheUninstallList_AndMarksNoKeyOfSettings()
    {
        string iss = InstallerScript.Text();

        Assert.DoesNotContain(InstallerScript.Section(iss, "Setup"), l => l.StartsWith("UninstallLogMode", StringComparison.OrdinalIgnoreCase));
        string[] settings = InstallerScript.Section(iss, "Registry").Where(l => l.Contains("Subkey: \"" + AddInServerContract.AppKeyPath, StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.NotEmpty(settings);
        Assert.All(settings, l => Assert.DoesNotContain("uninsdeletekey", l, StringComparison.OrdinalIgnoreCase));
    }
}
