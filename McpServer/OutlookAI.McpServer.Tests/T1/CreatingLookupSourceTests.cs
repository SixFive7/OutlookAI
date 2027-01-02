// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// No other place in the product asks Outlook for a folder in a way that can make it: what reads goes through
/// <c>SpecialFolders.Resolve</c>, which <see cref="ReadOnlyFolderLookupTests"/> holds, and the guards of the write tools through
/// a lookup that makes nothing (<see cref="FolderGuardTests"/>). Read from the source, because a new call would run only with
/// an Outlook.
/// </summary>
public sealed class CreatingLookupSourceTests
{
    // ------------------------------------------------------------------ the scan of the product's source

    /// <summary>
    /// Every member of the product that may call a lookup that can make a folder, and why. The test fails for any other member
    /// that calls <c>.GetDefaultFolder(</c>, <c>.GetSharedDefaultFolder(</c> or <c>GetDefaultFolderMayCreate(</c>: a path that
    /// only reads, or a guard of a write tool. The makers of drafts and the discard may make the folder they put a draft into.
    /// </summary>
    private static readonly Dictionary<string, string> ReviewedCreatingLookups = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["McpServer/OutlookAI.Core/Com/SpecialFolders::CallDefaultFolder"] =
            "the resolver's one call: for an Exchange store at once, for any other only when the folder is proven to be there",
        ["McpServer/OutlookAI.Core/Com/SpecialFolders::GetDefaultFolder"] =
            "ISpecialFolderStore.GetDefaultFolder as it asks Outlook, in ComSpecialFolderStore",
        ["McpServer/OutlookAI.Core/Com/SpecialFolders::GetDefaultFolderMayCreate"] =
            "the declaration of the product's own call that may make a folder",
        ["McpServer/OutlookAI.Core/Com/ArchiveFolderResolution::ResolveForMove"] =
            "archive_mail: it may make the Archive folder, and says so",
        ["McpServer/OutlookAI.Core/Com/ComposeSurface::TryPinProcess"] =
            "the hidden window that keeps Outlook up is opened on the default store's Inbox (NameSpace.GetDefaultFolder(6))",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::EnsureVisibleExplorer"] =
            "the tools that show something open Outlook's main window on the default store's Inbox (NameSpace.GetDefaultFolder(6))",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::TryCreateNewDraft"] =
            "may make it: the Drafts folder a new draft goes into, of the account's delivery store",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::TryCreateDerivedDraft"] =
            "may make it: the Drafts folder a reply or forward goes into, of the mail's own store",
        ["McpServer/OutlookAI.Core/Com/OutlookComSession::TryDiscardDraft"] =
            "may make it: the Deleted Items a discarded draft goes into",
    };

    [Fact]
    public void EveryCreatingLookupInTheProduct_IsOnTheReviewedList()
    {
        List<string> found = FindCreatingLookups();

        Assert.True(found.Count > 0, "the scan found no GetDefaultFolder call at all - it has stopped proving anything");

        List<string> unreviewed = found.Distinct(StringComparer.Ordinal)
            .Where(site => !ReviewedCreatingLookups.ContainsKey(site))
            .OrderBy(site => site, StringComparer.Ordinal)
            .ToList();
        Assert.True(
            unreviewed.Count == 0,
            "These product members call a lookup that makes the folder in a store that does not have it, and are not on "
            + "the reviewed list: " + string.Join(", ", unreviewed)
            + ". What only reads or compares uses SpecialFolders.Resolve; what may make a folder goes on the list, with its reason.");

        List<string> stale = ReviewedCreatingLookups.Keys
            .Where(site => !found.Contains(site, StringComparer.Ordinal))
            .OrderBy(site => site, StringComparer.Ordinal)
            .ToList();
        Assert.True(
            stale.Count == 0,
            "These reviewed sites no longer call a creating lookup - take them off the list so it keeps meaning something: "
            + string.Join(", ", stale));
    }

    [Theory]
    [InlineData("ResolveDefaultFolder")]
    [InlineData("CountOutboxItems")]
    [InlineData("ResolveNavigationFolder")]
    [InlineData("TryGetDefaultFolderInfo")]
    [InlineData("ResolveArchiveFolderCore")]
    public void EveryReadOnlyLookup_GoesThroughTheResolver(string member)
    {
        // The other half of the scan above: each of these reaches the resolver that makes nothing.
        string body = SourceText.MemberOf("McpServer/OutlookAI.Core/Com/OutlookComSession", member);

        Assert.True(
            body.Contains("SpecialFolders.Resolve(", StringComparison.Ordinal)
                || body.Contains("ResolveDefaultFolder(special", StringComparison.Ordinal)
                || body.Contains("ArchiveFolderResolution.ResolveReadOnly(", StringComparison.Ordinal),
            member + " no longer reaches the non-creating resolver");
        Assert.DoesNotContain(".GetDefaultFolder(", body, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("TargetRefusal", "SpecialFolderGuards.MoveTargetRefusal(")]
    [InlineData("VerifyMoveTarget", "TargetRefusal(")]
    [InlineData("CheckInDraftsFolder", "SpecialFolderGuards.DraftsFolderRefusal(")]
    [InlineData("IsInDeletedItems", "SpecialFolderGuards.IsInDeletedItems,")]
    public void EveryWriteToolGuard_GoesThroughTheNonCreatingGuard(string member, string guard)
    {
        // The two checks that only compare folders reach the guards, which are tested above.
        string body = SourceText.MemberOf("McpServer/OutlookAI.Core/Com/OutlookComSession", member);

        Assert.Contains(guard, body, StringComparison.Ordinal);
        Assert.DoesNotContain(".GetDefaultFolder(", body, StringComparison.Ordinal);
    }

    /// <summary>A call that can make a folder, or the product's own way to one, on a line of code.</summary>
    private static readonly Regex CreatingLookup = new Regex(
        @"\.GetDefaultFolder\s*\(|\.GetSharedDefaultFolder\s*\(|\bGetDefaultFolderMayCreate\s*\(",
        RegexOptions.CultureInvariant);

    /// <summary>
    /// Every line of the product that calls such a lookup, as <c>file::member</c>: the three projects of the mail server and the
    /// add-in. The tests and RemediationTools are not shipped.
    /// </summary>
    private static List<string> FindCreatingLookups()
    {
        string root = RepoPaths.RepoRoot();
        List<string> files = new List<string>();
        foreach (string project in new[] { "OutlookAI.Core", "OutlookAI.Core.AddIn", "OutlookAI.McpServer", "OutlookAI.ComHost" })
        {
            string dir = Path.Combine(root, "McpServer", project);
            Assert.True(Directory.Exists(dir), "product project is missing: " + dir);
            files.AddRange(Directory.EnumerateFiles(dir, "*.cs", SearchOption.AllDirectories)
                .Where(f => !IsBuildOutput(f)));
        }

        files.AddRange(Directory.EnumerateFiles(root, "*.cs", SearchOption.TopDirectoryOnly));
        foreach (string addInDir in new[] { "Services", "TaskPane" })
        {
            files.AddRange(Directory.EnumerateFiles(Path.Combine(root, addInDir), "*.cs", SearchOption.AllDirectories));
        }

        List<string> sites = new List<string>();
        foreach (string file in files)
        {
            string type = Path.Combine(Path.GetRelativePath(root, Path.GetDirectoryName(file)!), SourceText.TypeIn(file)).Replace('\\', '/');
            sites.AddRange(SourceText.Members(File.ReadAllText(file))
                .Where(m => SourceText.Lines(SourceText.CodeOnly(m.Text)).Any(line => CreatingLookup.IsMatch(line)))
                .Select(m => type + "::" + m.Name));
        }

        return sites;
    }

    private static bool IsBuildOutput(string path)
    {
        string normalized = path.Replace('\\', '/');
        return normalized.Contains("/bin/", StringComparison.OrdinalIgnoreCase)
            || normalized.Contains("/obj/", StringComparison.OrdinalIgnoreCase);
    }
}
