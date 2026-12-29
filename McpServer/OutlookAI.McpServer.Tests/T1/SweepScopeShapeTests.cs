using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the check of new mail says about where it looked.
/// <para>
/// GAP E2 - the default folder set is the arrival-path folders of each store and it does not descend. Stated as a token beside
/// the sentence in <c>sweep.scope</c>, both rendered from ONE classifier so that they cannot describe different breadths. Mail a
/// rule files elsewhere before the index has it is not lost any more: the numbers of mails differ and the search is refused
/// until the index has it (<see cref="SearchAnswerOrRefusalTests"/>).
/// </para>
/// </summary>
public sealed class SweepScopeShapeTests
{
    // ==================================================================== E2: the classifier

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
        // The default set is shallow by construction (SweepFolder, not SweepScopedFolderById), so
        // include_subfolders means nothing there - and a shape that implied otherwise would
        // be the E2 hole restated in a field.
        Assert.Equal(
            MailService.ClassifySweepScope(folderScoped: false, includeSubfolders: false),
            MailService.ClassifySweepScope(folderScoped: false, includeSubfolders: true));
    }

    [Fact]
    public void EveryDeclaredShape_HasItsOwnSentence_AndTheSentencesAreTheOnesCallersRead()
    {
        // The prose is rendered FROM the token, so a token nobody wrote a sentence for would
        // put an unexplained breadth in the payload. Read off the type so a new shape cannot
        // ship untested.
        foreach (string shape in AllSweepScopeShapes())
        {
            string sentence = MailService.DescribeSweepScope(shape);

            Assert.DoesNotContain("unknown sweep scope", sentence, StringComparison.Ordinal);
        }

        // Byte-for-byte what sweep.scope has always carried: this is a payload contract that
        // shipped, and the token was added beside it rather than in place of it.
        Assert.Equal(
            MailService.DefaultSweepScopeDescription,
            MailService.DescribeSweepScope(MailService.SweepScopeDefaultFolders));
        Assert.Equal("folder", MailService.DescribeSweepScope(MailService.SweepScopeFolder));
        Assert.Equal("folder (no subfolders)", MailService.DescribeSweepScope(MailService.SweepScopeFolderOnly));
    }

    // ================================================================ E2: through the tool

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

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void ACheckThatDidNotRun_SaysNowhere()
    {
        // Only the index has an attachment's text, so a search of attachments alone reads no new mail.
        SearchRequest request = SearchWorld.Request();
        request.AttachmentHitsOnly = true;
        using MailService service = SearchWorld.OneDataFile(out _).Service();

        SweepInfo sweep = service.Search(request).Sweep!;

        Assert.Equal((false, null, null), (sweep.Performed, sweep.Scope, sweep.ScopeShape));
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
