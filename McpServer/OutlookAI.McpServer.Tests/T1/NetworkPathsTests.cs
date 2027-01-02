// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which paths nothing may be asked about (<see cref="NetworkPaths"/>). Windows itself says here which computer is of the own
/// network, by the name alone and without asking that computer, so these tests need no network and reach none.
/// </summary>
public sealed class NetworkPathsTests
{
    [Theory]
    [InlineData(@"\\files.example\share\plan.pdf")]
    [InlineData("//files.example/share/plan.pdf")]
    [InlineData(@"/\files.example\share\plan.pdf")]
    [InlineData(@"\/files.example/share/plan.pdf")]
    [InlineData(@"\\?\UNC\files.example\share\plan.pdf")]
    [InlineData(@"\\.\UNC\files.example\share\plan.pdf")]
    [InlineData(@"\\.\unc\files.example\share\plan.pdf")]
    [InlineData("//?/UNC/files.example/share/plan.pdf")]
    [InlineData(@"\??\UNC\files.example\share\plan.pdf")]
    [InlineData(@"\\.\C:\..\UNC\files.example\share\plan.pdf")]
    public void AComputerWithADotInItsName_IsRefused_HoweverItIsWritten(string path)
    {
        string? why = NetworkPaths.WhyNotAsked(path);

        Assert.NotNull(why);
        Assert.StartsWith(
            "is on 'files.example', a computer that Windows does not count among the user's own network", why, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(@"\\192.0.2.7\share\plan.pdf")]
    [InlineData(@"\\3221225991\share\plan.pdf")]
    [InlineData(@"\\2001-db8--7.ipv6-literal.net\share\plan.pdf")]
    [InlineData(@"\\files.example@SSL\share\plan.pdf")]
    [InlineData(@"\\files.example@8080\share\plan.pdf")]
    [InlineData(@"\\files.\share\plan.pdf")]
    public void AnAddressInTheFormOfANumber_OrOfAWebServer_IsRefusedToo(string path)
    {
        Assert.NotNull(NetworkPaths.WhyNotAsked(path));
    }

    [Theory]
    [InlineData(@"C:\x\plan.pdf")]
    [InlineData("c:/x/plan.pdf")]
    [InlineData(@"\\?\C:\x\plan.pdf")]
    [InlineData(@"\\.\C:\x\plan.pdf")]
    [InlineData(@"\\files\share\plan.pdf")]
    [InlineData("//FILES/share/plan.pdf")]
    [InlineData(@"\\localhost\share\plan.pdf")]
    [InlineData(@"\\wsl.localhost\Debian\home\plan.pdf")]
    [InlineData(@"\\wsl$\Debian\home\plan.pdf")]
    public void AFileOfThisPc_OrOfAComputerWithAPlainName_MayBeAsked(string path)
    {
        Assert.Null(NetworkPaths.WhyNotAsked(path));
    }

    [Theory]
    [InlineData(@"\x\plan.pdf")]
    [InlineData("/x/plan.pdf")]
    [InlineData("plan.pdf")]
    [InlineData("C:plan.pdf")]
    [InlineData("\u00C9:\\x\\plan.pdf")]
    public void APathThatStartsFromWhateverIsCurrent_IsRefused(string path)
    {
        Assert.StartsWith("is not a full path", NetworkPaths.WhyNotAsked(path), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(@"\\.\pipe\outlookai")]
    [InlineData(@"\\?\Volume{12345678-1234-1234-1234-123456789012}\plan.pdf")]
    public void ADevicePathThatNamesNoDrive_IsRefused(string path)
    {
        Assert.StartsWith("is a device path that names no file on a drive", NetworkPaths.WhyNotAsked(path), StringComparison.Ordinal);
    }
}
