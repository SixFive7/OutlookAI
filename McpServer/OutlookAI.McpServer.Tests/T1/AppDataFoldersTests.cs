// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A profile folder that Windows does not give is an error, and never a path in the folder the program was started in, which
/// for the mail server is a project of whoever started the AI app.
/// </summary>
public sealed class AppDataFoldersTests
{
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("AppData\\Local")]
    public void AFolderThatIsNoWholePath_IsAnError_ThatNamesIt(string? given)
    {
        IOException told = Assert.ThrowsAny<IOException>(() => AppDataFolders.WholePath(given, "%APPDATA%"));
        Assert.Contains("%APPDATA%", told.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AWholePath_IsGivenAsItIs_AlsoOneThatCannotBeReachedNow()
    {
        Assert.Equal(@"\\server\profiles\ana\AppData", AppDataFolders.WholePath(@"\\server\profiles\ana\AppData", "%APPDATA%"));
        Assert.True(Path.IsPathFullyQualified(AppDataFolders.Roaming));
    }

    /// <summary>The other one that asks Windows, for the copy of an old Claude configuration, checks its path itself.</summary>
    [Fact]
    public void NothingElseInTheProduct_AsksWindowsForAProfileFolder()
    {
        Assembly[] product = { typeof(AppDataFolders).Assembly, typeof(ComGateway).Assembly, typeof(ComHostSupervisor).Assembly, typeof(OutlookTools).Assembly };
        IEnumerable<string> asking = product
            .SelectMany(a => a.GetTypes())
            .Where(t => IlReader.BodiesOf(t).SelectMany(IlReader.CalleesOf)
                .Any(m => m.DeclaringType == typeof(Environment) && m.Name == nameof(Environment.GetFolderPath)))
            .Select(t => t.Name);

        Assert.Equal(new[] { nameof(AppDataFolders), nameof(OldClaudeConfigCopy) }, asking.Order(StringComparer.Ordinal));
    }
}
