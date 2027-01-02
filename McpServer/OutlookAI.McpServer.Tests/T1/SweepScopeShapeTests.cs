// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a search says about where it looked for new mail: a word in <c>sweep.scopeShape</c> and a sentence in
/// <c>sweep.scope</c>, both made from one decision, so that they cannot differ. Without a folder in the question it is
/// the default folders of each store, without their subfolders. New mail that a rule put elsewhere before the index has
/// it makes the numbers of mails differ, and the search is refused until the index has it
/// (<see cref="SearchAnswerOrRefusalTests"/>).
/// </summary>
public sealed class SweepScopeShapeTests
{
    // ==================================================================== the decision

    [Theory]
    [InlineData(false, true, MailService.SweepScopeDefaultFolders)]
    [InlineData(false, false, MailService.SweepScopeDefaultFolders)]
    [InlineData(true, true, MailService.SweepScopeFolder)]
    [InlineData(true, false, MailService.SweepScopeFolderOnly)]
    public void TheScopeShape_IsDecidedByTheFolderScopeAndTheSubfolderFlagAlone(
        bool folderScoped, bool includeSubfolders, string expected)
    {
        Assert.Equal(expected, MailService.ClassifySweepScope(folderScoped, includeSubfolders));
    }

    [Fact]
    public void WithoutAFolder_TheSubfolderFlagCannotWidenTheDefaultSet()
    {
        // The default folders are always read without their subfolders, so include_subfolders changes nothing there,
        // and the word must not say that it does.
        Assert.Equal(
            MailService.ClassifySweepScope(folderScoped: false, includeSubfolders: false),
            MailService.ClassifySweepScope(folderScoped: false, includeSubfolders: true));
    }

    [Fact]
    public void EveryDeclaredShape_HasItsOwnSentence_AndTheSentencesAreTheOnesCallersRead()
    {
        // The words are read from the type, so that one added without a sentence fails here.
        foreach (string shape in AllSweepScopeShapes())
        {
            string sentence = MailService.DescribeSweepScope(shape);

            Assert.DoesNotContain("unknown sweep scope", sentence, StringComparison.Ordinal);
        }

        // An AI reads these sentences in the answer.
        Assert.Equal(
            MailService.DefaultSweepScopeDescription,
            MailService.DescribeSweepScope(MailService.SweepScopeDefaultFolders));
        Assert.Equal("folder", MailService.DescribeSweepScope(MailService.SweepScopeFolder));
        Assert.Equal("folder (no subfolders)", MailService.DescribeSweepScope(MailService.SweepScopeFolderOnly));
    }

    // ================================================================ through the tool

    [Theory]
    [Trait("TimeZone", "Machine")]
    [InlineData(false, true, MailService.SweepScopeDefaultFolders)]
    [InlineData(true, true, MailService.SweepScopeFolder)]
    [InlineData(true, false, MailService.SweepScopeFolderOnly)]
    public void ASearch_SaysWhereItLookedForNewMail(bool oneFolder, bool includeSubfolders, string expected)
    {
        SearchWorld world = SearchWorld.OneDataFile(out SearchWorld.Folder inbox);
        SearchRequest request = SearchWorld.Request(folderId: oneFolder ? inbox.Mailbox.Holding(world, "Projects/2026", 1).Id : null);
        request.IncludeSubfolders = includeSubfolders;
        using MailService service = world.Service();

        SearchOutcome outcome = service.Search(request);

        Assert.Equal((expected, MailService.DescribeSweepScope(expected)), (outcome.Sweep!.ScopeShape, outcome.Sweep.Scope));
    }

    // ===================================================================== fixtures

    private static IReadOnlyList<string> AllSweepScopeShapes()
    {
        return typeof(MailService)
            .GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(f => f.IsLiteral && f.FieldType == typeof(string)
                && f.Name.StartsWith("SweepScope", StringComparison.Ordinal))
            .Select(f => (string)f.GetRawConstantValue()!)
            .ToList();
    }
}
