// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The parts of the search tests' harness that need no Outlook: what it refuses to send, and how it waits for the guest's helper.
/// </summary>
public sealed class SearchTruthHarnessTests
{
    private const string Marker = "s1truth-0123456789";
    private static readonly string Tagged = LiveOutlookTestMailer.TaggedSubject(Marker, "label");

    [Fact]
    public void RawMail_GoesToTheLoopbackSink_ToTheHub_WithTagAndMarker()
    {
        Assert.Null(SinkInjector.Refuse("127.0.0.1", "hub@vm.invalid", Marker, new[] { Tagged }));
    }

    [Theory]
    [InlineData("192.0.2.1", "hub@vm.invalid", Marker)]
    [InlineData("mail.example.com", "hub@vm.invalid", Marker)]
    [InlineData("127.0.0.1", "someone@example.com", Marker)]
    [InlineData("127.0.0.1", "hub@vm.invalid", "short")]
    [InlineData("127.0.0.1", "hub@vm.invalid", "another-marker-0123")]
    public void RawMail_ToAnyOtherPlaceOrWithoutTheRunsMarker_IsRefused(string host, string hub, string marker)
    {
        Assert.NotNull(SinkInjector.Refuse(host, hub, marker, new[] { Tagged }));
    }

    [Fact]
    public void RawMail_WithOneUntaggedSubjectAmongThem_IsRefused()
    {
        Assert.NotNull(SinkInjector.Refuse("127.0.0.1", "hub@vm.invalid", Marker, new[] { Tagged, "label " + Marker }));
    }

    [Fact]
    public void TheHelpersAnswer_IsWaitedForWhileItIsHeld_AndNotForEver()
    {
        string path = Path.GetTempFileName();
        try
        {
            File.WriteAllText(path, "ended SearchFilterHost 12");
            var held = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None);
            Assert.Throws<IOException>(() => SearchServiceRequests.WhenLetGo(path, TimeSpan.Zero));
            using var letGo = new Timer(_ => held.Dispose(), null, 200, Timeout.Infinite);
            Assert.Equal("ended SearchFilterHost 12", SearchServiceRequests.WhenLetGo(path, TimeSpan.FromMinutes(1)));
        }
        finally
        {
            File.Delete(path);
        }
    }
}
