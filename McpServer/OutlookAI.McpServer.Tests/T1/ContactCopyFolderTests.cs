// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Audit;
using OutlookAI.Core.Contacts;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>A contact's copies go into the folder of a run, directly inside OutlookAI's own folder for them, and nowhere else.</summary>
public sealed class ContactCopyFolderTests
{
    private const string Run = "20260102T030405Z-a1b2";

    [Fact]
    public void TheFolderIsBesideTheAuditLog_SoATestProcessHasItsOwn()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - these tests would name the real folder");
        Assert.Equal(Path.Combine(AuditLog.EffectiveDirectory, "contacts"), ContactCopyFolder.Root);
        Assert.Equal(Path.Combine(ContactCopyFolder.Root, Run), ContactCopyFolder.OfRun(Run));
        Assert.True(ContactCopyFolder.IsOfRun(ContactCopyFolder.OfRun(Run)));
        Assert.True(ContactCopyFolder.IsOfRun(ContactCopyFolder.OfRun(Run).ToUpperInvariant()));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData(".")]
    [InlineData("..")]
    [InlineData("a.b")]
    [InlineData("a b")]
    [InlineData(@"a\b")]
    [InlineData("a/b")]
    [InlineData("a:b")]
    [InlineData("a*")]
    [InlineData("con")]
    [InlineData("LPT1")]
    [InlineData("\u00E9")]
    public void ANameThatIsNotPlainIsNoRun(string? name)
    {
        Assert.False(ContactCopyFolder.IsPlainName(name));
        Assert.Throws<ArgumentException>(() => ContactCopyFolder.OfRun(name!));
    }

    [Fact]
    public void AnyOtherFolderIsNotOfARun()
    {
        string root = ContactCopyFolder.Root;
        foreach (string? other in new[]
        {
            null, string.Empty, Run, root, root + @"\", root + @"\..\" + Run, root + @"\" + Run + @"\" + Run, root + @"\" + Run + @"\",
            root + "-old\\" + Run, @"C:\" + Run, @"\\?\" + root + @"\" + Run, root.Replace('\\', '/') + "/" + Run,
        })
        {
            Assert.False(ContactCopyFolder.IsOfRun(other), other);
        }
    }
}
