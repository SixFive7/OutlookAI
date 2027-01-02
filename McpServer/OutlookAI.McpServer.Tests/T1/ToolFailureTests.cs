// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The last line of the tool, FATAL, names the cause of a failure and not only the exception that Outlook's thread puts
/// around it.
/// </summary>
public sealed class ToolFailureTests
{
    [Fact]
    public void TheWholeChain_IsNamed_OuterFirst()
    {
        var cause = new System.Runtime.InteropServices.COMException("The property cannot be deleted.", unchecked((int)0x80070005));
        var wrapped = new InvalidOperationException("corpus undated probe failed.", cause);
        Assert.Equal(
            "InvalidOperationException: corpus undated probe failed. <- caused by: COMException: The property cannot be deleted.",
            ToolFailure.Describe(wrapped));
    }

    [Fact]
    public void ALoneException_IsNamedAsItWasBefore_TheControl()
    {
        // An exception without a cause stands there alone.
        Assert.Equal("ArgumentException: --store <display name> is required.", ToolFailure.Describe(new ArgumentException("--store <display name> is required.")));
    }

    [Fact]
    public void AnAggregate_IsFollowedIntoItsFirstInnerException()
    {
        var aggregate = new AggregateException("outer", new NotSupportedException("first"), new TimeoutException("second"));
        string text = ToolFailure.Describe(aggregate);
        Assert.Contains("<- caused by: NotSupportedException: first", text, StringComparison.Ordinal);

        // The message of an AggregateException quotes every one inside it; only the first is followed.
        Assert.DoesNotContain("TimeoutException", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ADeepChain_IsCut_AndSaysSo()
    {
        Exception ex = new InvalidOperationException("0");
        for (int i = 1; i < ToolFailure.MaxDepth + 3; i++)
        {
            ex = new InvalidOperationException(i.ToString(System.Globalization.CultureInfo.InvariantCulture), ex);
        }

        string text = ToolFailure.Describe(ex);
        Assert.EndsWith(" <- caused by: ...", text, StringComparison.Ordinal);
        Assert.Equal(ToolFailure.MaxDepth + 1, text.Split(" <- caused by: ").Length);
    }
}
