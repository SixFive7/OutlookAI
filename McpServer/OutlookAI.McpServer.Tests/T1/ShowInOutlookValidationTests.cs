// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The arguments of the tools that show something in Outlook (show_search_results, goto_folder, open_in_outlook) are checked
/// before anything touches Outlook or the index, so these run anywhere. The gateway may not start Outlook: a check that came
/// too late would end in an OutlookUnavailableException and not in the ArgumentException asked for here.
/// </summary>
public sealed class ShowInOutlookValidationTests : IDisposable
{
    private readonly MailService _service = new(new ComGateway(allowStartingOutlook: false));

    public void Dispose()
    {
        _service.Dispose();
    }

    [Theory]
    [InlineData("current_folder", 0)]
    [InlineData("all_folders", 1)]
    [InlineData("all_outlook", 2)]
    [InlineData("subfolders", 3)]
    [InlineData("  Current_Folder  ", 0)]
    public void MapSearchScope_KnownValues(string scope, int expected)
    {
        Assert.Equal(expected, MailService.MapSearchScope(scope));
    }

    [Theory]
    [InlineData("everything")]
    [InlineData("")]
    public void MapSearchScope_UnknownValues_Throw(string scope)
    {
        Assert.Throws<ArgumentException>(() => MailService.MapSearchScope(scope));
    }

    [Fact]
    public void ShowSearchResults_BlankQuery_Throws()
    {
        Assert.Throws<ArgumentException>(() => _service.ShowSearchResults("  "));
    }

    [Fact]
    public void ShowSearchResults_ControlCharacters_Throw()
    {
        Assert.Throws<ArgumentException>(() => _service.ShowSearchResults("a\nb"));
    }

    [Fact]
    public void ShowSearchResults_AFolderNameInsteadOfAnId_IsRefused()
    {
        Assert.Throws<ArgumentException>(() => _service.ShowSearchResults("term", "current_folder", "Inbox", null));
    }

    [Fact]
    public void ShowSearchResults_UnknownScope_Throws()
    {
        Assert.Throws<ArgumentException>(() => _service.ShowSearchResults("term", "everywhere"));
    }

    [Fact]
    public void GotoFolder_ABlankIdOrNoTarget_IsRefused()
    {
        Assert.Throws<ArgumentException>(() => _service.GotoFolder("  "));
        Assert.Throws<ArgumentException>(() => _service.GotoFolder(null, null));
    }

    [Fact]
    public void OpenInOutlook_UnknownHitId_Throws()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(() => _service.OpenInOutlook("h424242"));
        Assert.Contains("Unknown id", ex.Message, StringComparison.Ordinal);
    }
}
