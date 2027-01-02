// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The check that many tests lean on for the order of two steps in a source text or of two parts in an answer.</summary>
public sealed class TextOrderTests
{
    [Fact]
    public void TwoPartsInTheirOrder_Pass()
    {
        TextOrder.Holds("Guard(); Delete(); Guard();", "Guard();", "Delete();");
    }

    [Theory]
    [InlineData("Delete();")]
    [InlineData("Guard();")]
    [InlineData("Delete(); Guard();")]
    public void APartThatIsMissing_OrStandsTooEarly_Fails(string text)
    {
        Assert.ThrowsAny<XunitException>(() => TextOrder.Holds(text, "Guard();", "Delete();"));
    }
}
