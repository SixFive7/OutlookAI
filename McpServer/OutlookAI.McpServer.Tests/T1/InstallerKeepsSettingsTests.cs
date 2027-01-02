// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An uninstall keeps the person's settings, also on a PC that ever had v3.1.0.325. That version's setup marked the whole of
/// <c>HKCU\Software\OutlookAI</c> for deletion, and an update adds its uninstall list to the one already there, so every later
/// uninstall carries the mark out. The uninstaller renames the key before that and gives it its name back afterwards. Its
/// Pascal runs nowhere in this suite, so these tests hold the order of its steps and the names it uses; the release rehearsal
/// checks the uninstall itself (<c>Testbed/host/Invoke-ReleaseRehearsal.ps1</c>).
/// </summary>
public sealed class InstallerKeepsSettingsTests
{
    private static string Constant(string iss, string name)
    {
        Match m = Regex.Match(iss, "^  " + Regex.Escape(name) + " = '([^']*)';\\r?$", RegexOptions.Multiline);
        Assert.True(m.Success, "Installer.iss has no constant " + name);
        return m.Groups[1].Value;
    }

    [Fact]
    public void TheSettingsAreOutOfReachExactlyWhileTheUninstallListIsCarriedOut()
    {
        string iss = InstallerScript.Text();
        string uninstall = InstallerScript.Routine(iss, "procedure", "CurUninstallStepChanged");

        // Inno Setup carries the list out between usUninstall and usPostUninstall. Everything that reads or
        // writes the settings, the AI apps' step among it, comes before they are set aside.
        Assert.Equal(
            new[] { "PutSettingsBack", "TakeBackPreviousVersion", "RemoveCompromisedTrustEntries", "RemoveCompromisedCertificate", "UnregisterFromClients", "SetSettingsAside", "TakeMailServerAway" },
            InstallerScript.StepsAt(uninstall, "usUninstall"));
        Assert.Equal(new[] { "PutSettingsBack", "ClearUpAfterUninstall" }, InstallerScript.StepsAt(uninstall, "usPostUninstall"));

        // An uninstall that ends in an error skips usPostUninstall, and never DeinitializeUninstall.
        Assert.Contains("PutSettingsBack;", InstallerScript.Routine(iss, "procedure", "DeinitializeUninstall"), StringComparison.Ordinal);
    }

    /// <summary>
    /// Inno Setup calls PrepareToInstall before its first change, and stops when it gives a text back. Settings that stay aside would
    /// make of this PC one where nobody ever switched an app off, and OutlookAI would go back into all of them.
    /// </summary>
    [Fact]
    public void SetupPutsBackWhatABrokenOffUninstallHadSetAside_OrInstallsNothing()
    {
        string iss = InstallerScript.Text();

        Assert.Matches(@"(?s)PutSettingsBack;\s+Result := '';\s+if RegKeyExists\(HKCU, KeptSettingsKey\) then\s+Result := '[^']", InstallerScript.Routine(iss, "function", "PrepareToInstall"));
        Assert.DoesNotContain("PutSettingsBack", InstallerScript.Routine(iss, "procedure", "CurStepChanged"), StringComparison.Ordinal);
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
        Assert.Equal(AddInServerContract.KeptSettingsKeyPath, kept);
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
    /// The list stays Inno Setup's own, and every update adds to it: begun anew, it would forget the files and folders only an
    /// earlier version installed. And nothing setup writes marks the settings again.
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
