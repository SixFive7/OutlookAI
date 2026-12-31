// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The live tests' check for a custom form in a mail (<see cref="FormProperties"/>). It said "absent" for a property it could
/// not read until 2026-12-28, and so no measurement noticed the form that Outlook's "Message" page left in every draft.
/// </summary>
public sealed class FormPropertiesTests
{
    private const int NotFound = unchecked((int)0x8004010F);

    [Fact]
    public void OnlyMapisOwnNotFound_IsAbsent()
    {
        FormPropertyReading reading = FormProperties.Read(_ => throw new COMException("The property is unknown or cannot be found.", NotFound));

        Assert.True(reading.NoneThere);
        Assert.Equal("it has none", reading.ToString());
    }

    [Theory]
    [InlineData(unchecked((int)0x8007000E))] // out of memory: the value is too large to be handed over
    [InlineData(unchecked((int)0x80070005))] // access denied
    [InlineData(unchecked((int)0x80004005))]
    public void AnyOtherFailure_IsAPropertyNothingIsKnownOf(int hresult)
    {
        FormPropertyReading reading = FormProperties.Read(_ => throw new COMException("no", hresult));

        Assert.False(reading.NoneThere);
        Assert.Empty(reading.Present);
        Assert.Equal(FormProperties.All.Count, reading.Unreadable.Count);
        Assert.Contains("PidLidPageDirStream (COMException 0x" + hresult.ToString("X8", System.Globalization.CultureInfo.InvariantCulture), reading.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void AnAnswerWithNoValue_IsNoAnswer()
    {
        Assert.False(FormProperties.Read(_ => null).NoneThere);
    }

    [Fact]
    public void APropertyThatIsThere_IsNamed()
    {
        FormPropertyReading reading = FormProperties.Read(
            tag => tag.EndsWith("85420003", StringComparison.Ordinal) ? 0x01000000 : throw new COMException("no", NotFound));

        Assert.False(reading.NoneThere);
        Assert.Equal("PidLidCustomFlag", Assert.Single(reading.Present));
        Assert.Equal("it has PidLidCustomFlag", reading.ToString());
    }

    /// <summary>What Outlook answers of a draft without a form: the flag, and "not supported" for the streams.</summary>
    [Theory]
    [InlineData(0, true)]
    [InlineData(null, true)]
    [InlineData(0x01000000, false)]
    public void TheFlagSettlesIt_WhenOutlookWillNotGiveTheStreams(int? flag, bool noneThere)
    {
        const int notSupported = unchecked((int)0x80040102);
        FormPropertyReading reading = FormProperties.Read(tag =>
            !tag.EndsWith("85420003", StringComparison.Ordinal) ? throw new COMException("no", notSupported)
            : flag == null ? throw new COMException("no", NotFound)
            : flag.Value);

        Assert.Equal(noneThere, reading.NoneThere);
        Assert.Equal(FormProperties.All.Count - 1, reading.Unreadable.Count);
        Assert.Contains("PidLidFormStorage (COMException 0x80040102", reading.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void AFlagOfZero_IsNoForm()
    {
        Assert.True(FormProperties.Read(
            tag => tag.EndsWith("85420003", StringComparison.Ordinal) ? 0 : throw new COMException("no", NotFound)).NoneThere);
    }
}
