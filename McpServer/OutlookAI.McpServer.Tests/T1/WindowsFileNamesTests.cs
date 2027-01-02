// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The path rules that save_attachment and the draft tools share (<see cref="WindowsFileNames"/>): which paths are
/// device paths, which ':' names a stream, and which names end in a dot or a space. The device names are in
/// <see cref="AttachmentFileWriterTests"/>, and what the draft tools do with all of it is in
/// <see cref="DraftAttachmentsTests"/>.
/// </summary>
public sealed class WindowsFileNamesTests
{
    [Theory]
    [InlineData(@"\\?\C:\x\offer.pdf")]
    [InlineData(@"\\.\C:\x\offer.pdf")]
    [InlineData(@"\??\C:\x\offer.pdf")]
    [InlineData("//?/C:/x/offer.pdf")]
    [InlineData("//./pipe/outlookai")]
    [InlineData(@"\\?/C:\x")]
    [InlineData(@"/\.\C:\x")]
    [InlineData(@"\\?\UNC\server\share\offer.pdf")]
    [InlineData(@"\\.\")]
    public void ADeviceNamespacePath_IsOne_WithEitherSeparator(string path)
    {
        Assert.True(WindowsFileNames.IsDeviceNamespacePath(path));
    }

    [Theory]
    [InlineData(@"\\server\share\offer.pdf")]
    [InlineData(@"C:\x\offer.pdf")]
    [InlineData(@"\x\offer.pdf")]
    [InlineData("offer.pdf")]
    [InlineData(@"\\?")]
    [InlineData("/??/C:/x")]
    [InlineData(@"\\??\C:\x")]
    [InlineData(@"\\..\x")]
    [InlineData(@"\.\x")]
    [InlineData("")]
    [InlineData(null)]
    public void AnythingElse_IsNot(string? path)
    {
        Assert.False(WindowsFileNames.IsDeviceNamespacePath(path));
    }

    [Theory]
    [InlineData(@"C:\x\offer.pdf:hidden")]
    [InlineData(@"C:\x\offer.pdf::$DATA")]
    [InlineData(@"C:\x:y\offer.pdf")]
    [InlineData("C:offer.pdf")]
    [InlineData("C:")]
    [InlineData("offer.pdf:hidden")]
    [InlineData(@"\\server\share\offer.pdf:hidden")]
    [InlineData(@"\\.\C:\x\offer.pdf")]
    public void AColonThatIsNotAFullPathsDrive_IsBeyondTheDrive(string path)
    {
        // The last one is why the draft tools take the prefix off a device path before they ask this.
        Assert.True(WindowsFileNames.HasColonBeyondTheDrive(path));
    }

    [Theory]
    [InlineData(@"C:\x\offer.pdf")]
    [InlineData("C:/x/offer.pdf")]
    [InlineData(@"z:\")]
    [InlineData(@"\\server\share\offer.pdf")]
    [InlineData("offer.pdf")]
    [InlineData("")]
    public void ADrivesOwnColon_OrNone_IsNot(string path)
    {
        Assert.False(WindowsFileNames.HasColonBeyondTheDrive(path));
    }

    [Theory]
    [InlineData(@"C:\x\offer.pdf", true)]
    [InlineData("z:/", true)]
    [InlineData("C:offer.pdf", false)]
    [InlineData("C:", false)]
    [InlineData("\u00C9:/x/offer.pdf", false)]
    [InlineData(@"1:\x\offer.pdf", false)]
    [InlineData(@"\x\offer.pdf", false)]
    [InlineData(@"\\server\share\offer.pdf", false)]
    [InlineData("", false)]
    public void ADriveIsALetterFromAToZ_WithItsColonAndASeparator(string path, bool starts)
    {
        Assert.Equal(starts, WindowsFileNames.StartsWithDrive(path));
    }

    [Theory]
    [InlineData("offer.pdf.", true)]
    [InlineData("offer.pdf ", true)]
    [InlineData("offer.pdf. . .", true)]
    [InlineData(".", true)]
    [InlineData("..", true)]
    [InlineData("offer.pdf", false)]
    [InlineData(".hidden", false)]
    [InlineData(" offer.pdf", false)]
    [InlineData("", false)]
    public void ANameEndingInADotOrASpace_IsOne(string name, bool ends)
    {
        Assert.Equal(ends, WindowsFileNames.EndsInDotOrSpace(name));
    }

    [Fact]
    public void TheLongestOrdinaryPath_IsMaxPathWithoutItsNull()
    {
        Assert.Equal(259, WindowsFileNames.MaxPathChars);
    }
}
