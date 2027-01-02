// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The ConversationID that Outlook makes from a topic (<see cref="ConversationIdHashes"/>).</summary>
public sealed class ConversationIdHashesTests
{
    [Fact]
    public void AnIdFromATopic_IsTheMd5OfItsCapitalsInUtf16()
    {
        // The MD5 of the six bytes of "ABC" in UTF-16LE.
        Assert.Equal("716774B53A92B98525BBA179A159CC71", ConversationIdHashes.OfTopic("ABC"));
        Assert.Equal(ConversationIdHashes.OfTopic("ABC"), ConversationIdHashes.OfTopic("abc"));
    }
}
