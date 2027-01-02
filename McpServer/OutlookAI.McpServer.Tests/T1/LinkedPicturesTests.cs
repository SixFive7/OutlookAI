// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Which of a draft's links <see cref="ComposeDocument.EmbedLinkedPictures(object)"/> breaks.</summary>
public sealed class LinkedPicturesTests
{
    [Fact]
    public void APictureThatWordRefuses_StaysLinked_AndTheNextIsEmbedded()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("See {P 40x40} and {P 30x30}.|");
        draft.Linked.UnionWith(new[] { 1, 2 });
        _ = draft.StaysLinked.Add(1);

        Assert.Equal(1, ComposeDocument.EmbedLinkedPictures(draft));
        Assert.Equal(new[] { 1 }, draft.Linked);
    }

    /// <summary>A person pasted it as a link, so that it follows its workbook.</summary>
    [Fact]
    public void AnOfficeObjectLinkedToItsFile_StaysLinked()
    {
        FakeWordDocument draft = FakeWordDocument.Draft("See {P 40x40} and {O 100x50}.|");
        draft.Linked.UnionWith(new[] { 1, 2 });

        Assert.Equal(1, ComposeDocument.EmbedLinkedPictures(draft));
        Assert.Equal(new[] { 2 }, draft.Linked);
    }
}
