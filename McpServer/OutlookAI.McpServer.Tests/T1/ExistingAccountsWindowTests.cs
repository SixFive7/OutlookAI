using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The Exchange accounts that exist, in OutlookAI Settings (Q145 (a)): Outlook deletes older mail from the PC when their offline
/// period gets shorter, so nothing may change before the person said Yes. The add-in is built only on the maintainer's
/// workstation, so this reads its source, as <see cref="AiAppsTabTests"/> does; what is asked and written is
/// <see cref="ExistingAccountsTests"/>'s.
/// </summary>
public sealed class ExistingAccountsWindowTests
{
    private static string Source(string file) => File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", file));

    private static string Member(string file, string declarationStart) =>
        SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(Source(file)), declarationStart, "        ", "TaskPane/" + file));

    private static readonly string Choice = Member("SettingsDialog.cs", "private void OnCachedModeChoiceChanged(");
    private static readonly string Button = Member("SettingsDialog.ExistingAccounts.cs", "private void OnExistingAccountsFollow(");

    [Fact]
    public void NothingIsStoredOrWritten_BeforeTheQuestionIsAnswered()
    {
        int asked = Choice.IndexOf("if (MayTakeMailOffThisPc(period, sharedFolders))", StringComparison.Ordinal);
        Assert.True(asked > 0);
        foreach (string change in new[] { "OutlookTuningService.SetCachedModeChoice(", "SetExistingAccounts(", "OutlookTuningService.ReconcileFromUi(" })
        {
            Assert.InRange(Choice.IndexOf(change, StringComparison.Ordinal), asked, Choice.Length);
        }

        Assert.Matches(@"if \(MayTakeMailOffThisPc\(period, sharedFolders\)\)\s*SetExistingAccounts\(period, sharedFolders\);", Button);

        // After a No the list goes back to what holds.
        Assert.EndsWith("\n            RefreshFromState();", Choice.TrimEnd(), StringComparison.Ordinal);
    }

    [Fact]
    public void OnlyTheChoiceAndTheButtonSetThem_AndNoIsTheAnswerOfAStrayEnter()
    {
        string all = string.Concat(Directory.GetFiles(RepoPaths.RepoRoot(), "*.cs").Concat(Directory.GetFiles(Path.Combine(RepoPaths.RepoRoot(), "TaskPane"), "*.cs"))
            .Concat(Directory.GetFiles(Path.Combine(RepoPaths.RepoRoot(), "Services"), "*.cs")).Select(File.ReadAllText));

        Assert.Single(Regex.Matches(all, @"OutlookTuningService\.SetExistingAccounts\("));
        Assert.Equal(2, Regex.Matches(all, @"(?<!\.|ExistingAccountsChange |void )\bSetExistingAccounts\(").Count);
        Assert.Contains("SaysYes(question, ", Member("SettingsDialog.ExistingAccounts.cs", "private bool MayTakeMailOffThisPc("), StringComparison.Ordinal);
        Assert.Contains("MessageBoxDefaultButton.Button2", Member("SettingsDialog.cs", "private bool SaysYes("), StringComparison.Ordinal);
    }
}
