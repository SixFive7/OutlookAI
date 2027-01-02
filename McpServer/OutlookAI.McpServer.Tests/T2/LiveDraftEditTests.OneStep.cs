// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What one change of a mail (<see cref="OneUndoStep"/>) is for the person who undoes it, where Word has more to do than
/// that one change: another mail that is worked in, and Track Changes.
/// </summary>
public sealed partial class LiveDraftEditTests
{
    /// <summary>A number, because Outlook corrects none while it is typed.</summary>
    private const string TypedInTheOther = "4711";

    /// <summary>
    /// The undo record is the one of all of Word, and what somebody does in another mail can end it. So while another mail is in
    /// front, and when somebody types in it halfway: a change that fails is gone to the last character, and what was typed in
    /// the other mail stays. One that is made is one undo when nobody typed; how many it is when somebody did is written down.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void AChangeWhileAnotherMailIsInFront_IsOneUndo_AndOneThatFailsIsTakenBack(bool typedHalfway)
    {
        WithDraft("behind", "none", "<p>Line one</p><p>Line two</p>", draft => WithDraft("front", "none", "<p>The other mail</p>", other =>
        {
            IntPtr front = LiveOutlookTestMailer.ReadOpenDraft(Hub, other.EntryId, Marker)!.Window;
            int rounds = 0;
            foreach (string? failure in new[] { "refused", null })
            {
                string what = (failure == null ? "a change that is made" : "a change that fails") + (typedHalfway ? ", with somebody typing in the other mail" : string.Empty);
                TestWin32.TakeForeground(front);
                Thread.Sleep(500);
                Assert.True(TestWin32.GetForegroundWindow() == front, "the other mail is not in front for " + what);
                In(draft, document =>
                {
                    string before = OpenDraftDocument.Whole(document);
                    OneUndoStep.Outcome outcome = OneUndoStep.Run(document, "test", () =>
                    {
                        _ = Write(document, "New one\nNew two");
                        if (typedHalfway)
                        {
                            TypeInTheOther(other, front, ++rounds);
                        }

                        TypeAt(document, 0, "Added. ");
                        if (failure != null)
                        {
                            throw new DraftWriteException(failure);
                        }
                    });
                    string made = OpenDraftDocument.Whole(document);
                    Say(what + ": " + (outcome.Error ?? "no error") + ", partly changed " + outcome.PartlyChanged + ": " + made);
                    Check(outcome.Error == failure && !outcome.PartlyChanged, "the outcome of " + what);
                    Check(!HasTheStepsMark(document), "no mark stays behind after " + what);
                    if (failure != null)
                    {
                        Same(before, document, what + " leaves the mail as it was");
                        return;
                    }

                    Check(made.Contains("Added. New one", StringComparison.Ordinal), what + " stands in the mail");
                    int presses = 0;
                    while (presses < OneUndoStep.MostSteps && OpenDraftDocument.Whole(document) != before && (bool)((dynamic)document).Undo(1))
                    {
                        presses++;
                    }

                    Say(what + " took " + presses.ToString(CultureInfo.InvariantCulture) + " undo(s)");
                    Same(before, document, "undone, " + what + " leaves nothing");
                    Check(typedHalfway || presses == 1, what + " is one undo");
                });
                In(other, document => Check(
                    Regex.Count(OpenDraftDocument.Whole(document), TypedInTheOther) == rounds,
                    "what was typed in the other mail stays there after " + what + ": " + OpenDraftDocument.Whole(document)));
            }
        }));
    }

    /// <summary>
    /// With Word's Track Changes on, what a change replaces is gone and does not stay struck through, one undo brings it back,
    /// one that fails is taken back, and Track Changes is on afterwards, as the person had it.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AChangeWithTrackChangesOn_StandsAsItIsWritten_AndIsOneUndo()
    {
        WithDraft("tracked", "none", "<p>Line one</p><p>Line two</p>", draft => In(draft, document =>
        {
            ((dynamic)document).TrackRevisions = true;
            foreach (string? failure in new[] { "refused", null })
            {
                string what = failure == null ? "a change that is made with Track Changes on" : "a change that fails with Track Changes on";
                string before = OpenDraftDocument.Whole(document);
                OneUndoStep.Outcome outcome = OneUndoStep.Run(document, "test", () =>
                {
                    _ = Write(document, "New one\nNew two");
                    if (failure != null)
                    {
                        throw new DraftWriteException(failure);
                    }
                });
                string made = OpenDraftDocument.Whole(document);
                int tracked = TrackedChanges(document);
                Say(what + ": " + (outcome.Error ?? "no error") + ", " + tracked.ToString(CultureInfo.InvariantCulture) + " tracked change(s): " + made);
                Check(outcome.Error == failure && !outcome.PartlyChanged, "the outcome of " + what);
                Check(tracked == 0, what + " leaves nothing struck through");
                Check((bool)((dynamic)document).TrackRevisions, "Track Changes is on again after " + what);
                if (failure != null)
                {
                    Same(before, document, what + " leaves the mail as it was");
                    continue;
                }

                Check(made.Contains("New one", StringComparison.Ordinal) && !made.Contains("Line one", StringComparison.Ordinal), what + " takes the place of the text");
                Undo(document, before, what);
                Check((bool)((dynamic)document).TrackRevisions && TrackedChanges(document) == 0, "and the undo leaves Track Changes on and nothing struck through");
            }
        }));
    }

    /// <summary>Types in the other mail as a person does, and waits until it stands there.</summary>
    private void TypeInTheOther(DraftOutcome other, IntPtr window, int times)
    {
        foreach (char key in TypedInTheOther)
        {
            Assert.True(TestInput.Type(window, key), "the other mail's window did not get the key");
            Thread.Sleep(50);
        }

        bool there = false;
        for (int i = 0; i < 50 && !there; i++)
        {
            Thread.Sleep(200);
            In(other, document => there = Regex.Count(OpenDraftDocument.Whole(document), TypedInTheOther) == times);
        }

        Check(there, "the keys reached the other mail");
    }

    private static bool HasTheStepsMark(object document)
    {
        object? marks = null;
        try
        {
            marks = ((dynamic)document).Bookmarks;
            ((dynamic)marks!).ShowHidden = true;
            return (bool)((dynamic)marks).Exists(OneUndoStep.Mark);
        }
        finally
        {
            ComObjects.Release(marks);
        }
    }

    private static int TrackedChanges(object document)
    {
        object? changes = null;
        try
        {
            changes = ((dynamic)document).Revisions;
            return (int)((dynamic)changes!).Count;
        }
        finally
        {
            ComObjects.Release(changes);
        }
    }
}
