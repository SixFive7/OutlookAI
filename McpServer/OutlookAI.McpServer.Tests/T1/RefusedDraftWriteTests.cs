using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A write into a draft that Word or the disk refuses halfway (<see cref="ComposeDocument"/>; question 223, 2026-12-28): the
/// marks are where they were, so a signature that is still there is still known to be one, and what was open is as it was
/// (<see cref="DraftAsOpened.IsStillIn"/>).
/// </summary>
public sealed class RefusedDraftWriteTests
{
    [Fact]
    public void EveryWrite_LeavesTheMarksAsTheyWere_WhenItsSecondStepIsRefused()
    {
        // Step one takes the signature's mark away, and step two text out of the draft.
        FakeWordDocument draft = FakeWordDocument.Draft("Typed.||", "J. Voorbeeld|");
        string before = draft.Everything;
        DraftAsOpened opened = DraftAsOpened.Read(draft, onScreen: true);

        Refused(() => ComposeDocument.RemoveSignature(draft).Ok);
        Refused(() => ComposeDocument.ApplySignature(draft, typeof(RefusedDraftWriteTests).Assembly.Location).Applied);

        // An HTML body goes to Word through a temporary file, and a full disk is no failure of Word's.
        draft.FailsWith = () => new IOException("the disk is full");
        Refused(() =>
        {
            (bool inserted, string? error) = ComposeDocument.WriteDraftHtml(draft, "<p>New.</p>", replaceToEndWhenNoBoundary: true);
            Assert.Equal(inserted ? null : nameof(IOException), error);
            return inserted;
        });

        draft.FailChange = 0;
        Assert.Equal((true, null), ComposeDocument.WriteDraftText(draft, "New.", DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true));
        Assert.False(opened.IsStillIn(draft));

        void Refused(Func<bool> write)
        {
            draft.CountFrom();
            draft.FailChange = 2;
            Assert.False(write());
            Assert.Equal(before, draft.Everything);
            Assert.True(opened.IsStillIn(draft));
        }
    }
}
