// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The Exchange accounts that exist, in OutlookAI Settings: Outlook deletes older mail from the PC when their offline period
/// gets shorter, so nothing may change before the person said Yes. The machine that runs these tests cannot build the add-in, so
/// this reads its source, as <see cref="AiAppsTabTests"/> does; what is asked and written is <see cref="ExistingAccountsTests"/>'s.
/// </summary>
public sealed class ExistingAccountsWindowTests
{
    private const string Dialog = "TaskPane/SettingsDialog";

    private static string Member(string declarationStart) =>
        SourceText.CodeOnly(SourceText.MemberBody(SourceText.Lines(SourceText.OfType(Dialog)), declarationStart, "        ", Dialog));

    private static readonly string Choice = Member("private void OnCachedModeChoiceChanged(");
    private static readonly string Button = Member("private void OnExistingAccountsFollow(");

    [Fact]
    public void NothingIsStoredOrWritten_BeforeTheQuestionIsAnswered()
    {
        int asked = Choice.IndexOf("if (MayTakeMailOffThisPc(period, sharedFolders, out IReadOnlyList<ExistingAccount> asked))", StringComparison.Ordinal);
        Assert.True(asked > 0);
        foreach (string change in new[] { "OutlookTuningService.SetCachedModeChoice(", "SetExistingAccounts(", "OutlookTuningService.ReconcileFromUi(" })
        {
            Assert.InRange(Choice.IndexOf(change, StringComparison.Ordinal), asked, Choice.Length);
        }

        Assert.Matches(@"if \(MayTakeMailOffThisPc\(period, sharedFolders, out IReadOnlyList<ExistingAccount> asked\)\)\s*SetExistingAccounts\(asked, period, sharedFolders\);", Button);
        Assert.Contains("SetExistingAccounts(asked, period, sharedFolders);", Choice, StringComparison.Ordinal);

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
        Assert.Contains("MessageBoxDefaultButton.Button2", Member("private bool MayTakeMailOffThisPc("), StringComparison.Ordinal);
    }
}
