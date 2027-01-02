// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What one change of a mail (<see cref="OneUndoStep"/>) is for the person who undoes it, while another mail is worked in and
/// where Word's Track Changes is on.
/// </summary>
public sealed partial class LiveDraftEditTests
{
    /// <summary>A number, because Outlook corrects none while it is typed.</summary>
    private const string TypedInTheOther = "4711";

    /// <summary>How many undos a small change may be while another mail is in front. Four and five are measured.</summary>
    private const int AFewUndos = 10;

    /// <summary>A mail that has Track Changes on, with one word that is taken out and one that is put in, as Word writes them.</summary>
    private const string HtmlWithTrackChangesOn =
        "<html xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:w=\"urn:schemas-microsoft-com:office:word\" xmlns=\"http://www.w3.org/TR/REC-html40\">"
        + "<head><!--[if gte mso 9]><xml><w:WordDocument><w:View>Normal</w:View><w:TrackRevisions/></w:WordDocument></xml><![endif]--></head>"
        + "<body><div class=WordSection1><p class=MsoNormal>Line <del cite=\"mailto:Jane\" datetime=\"2026-01-01T10:00\">zero</del>"
        + "<ins cite=\"mailto:Jane\" datetime=\"2026-01-01T10:00\">one</ins></p><p class=MsoNormal>Line two</p></div></body></html>";

    /// <summary>
    /// Word keeps an undo record only for the mail that somebody worked in last. While that is another mail, a change takes a few
    /// undos and not one, and all of it goes back. One that fails is gone to the last character, and what was typed in the other
    /// mail stays. The same when somebody types in the other mail halfway. The change's mark can still be in the mail once its text
    /// is undone; a later change that fails is taken back all the same, and not what was typed before it.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void AChangeWhileAnotherMailIsInFront_GoesBackInAFewUndos_AndOneThatFailsIsTakenBack(bool typedHalfway)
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
                    Check(presses <= AFewUndos, what + " is a few undos");

                    Say("its mark is still there: " + HasTheStepsMark(document));
                    TypeAt(document, 0, "Typed since. ");
                    string kept = OpenDraftDocument.Whole(document);
                    outcome = OneUndoStep.Run(document, "test", () =>
                    {
                        _ = Write(document, "New one\nNew two");
                        throw new DraftWriteException("refused");
                    });
                    Check(outcome.Error == "refused" && !outcome.PartlyChanged, "the outcome of a later change that fails");
                    Same(kept, document, "a later change that fails leaves what was typed before it");
                });
                In(other, document => Check(
                    Regex.Count(OpenDraftDocument.Whole(document), TypedInTheOther) == rounds,
                    "what was typed in the other mail stays there after " + what + ": " + OpenDraftDocument.Whole(document)));
            }
        }));
    }

    /// <summary>
    /// Word tracks nothing that is done in a mail. A program cannot turn Track Changes on there, and in a mail whose own HTML has it
    /// on, what is replaced, put in, taken out or typed is no tracked change either. So what a change replaces is gone and not
    /// struck through, and the product has nothing to turn off before it writes.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    public void WordTracksNothingInAMail_AlsoWhereTrackChangesIsOn(bool byItsHtml)
    {
        WithDraft("tracked", "none", "<p>Line one</p><p>Line two</p>", draft =>
        {
            if (byItsHtml)
            {
                In(draft, _ => { }, saveAndClose: true);
                LiveOutlookTestMailer.SetDraftHtmlBody(Hub, draft.EntryId, Marker, HtmlWithTrackChangesOn);
                _ = Service.OpenInOutlook(draft.EntryId);
            }

            In(draft, document =>
            {
                Say("as it is opened: " + Tracking(document) + ", read as " + OpenDraftDocument.Escaped(ComposeDocument.ReadDraftText(document)));
                if (!byItsHtml)
                {
                    ((dynamic)document).TrackRevisions = true;
                }

                Check((bool)((dynamic)document).TrackRevisions == byItsHtml, "Track Changes is on where the mail's HTML has it on, and only there");
                string before = OpenDraftDocument.Whole(document);

                OneUndoStep.Outcome outcome = OneUndoStep.Run(document, "test", () => _ = Write(document, "New one\nNew two"));

                NothingIsTracked(document, "a change", "New one\\x0DNew two", without: "Line");
                Check(outcome.Error == null, "the change goes through: " + outcome.Error);
                Undo(document, before, "the change");
                Check(OneUndoStep.Run(document, "test", () => _ = Write(document, "New one\nNew two")).Error == null, "the change is made again");

                TypeAt(document, 0, "Added. ");
                WithRange(document, 0, 5, range => range.Text = "More");
                (int start, int end) = OpenDraftDocument.Find(document, "two");
                Delete(document, start, end);
                NothingIsTracked(document, "a row of small edits", "More. New one\\x0DNew ", without: "two");
                OpenDraftDocument.Select(document, 0, 4);
            });

            IntPtr window = LiveOutlookTestMailer.ReadOpenDraft(Hub, draft.EntryId, Marker)!.Window;
            TestWin32.TakeForeground(window);
            Thread.Sleep(500);
            Assert.True(TestInput.Type(window, '7'), "the mail's window did not get the key");
            Thread.Sleep(1000);
            In(draft, document => NothingIsTracked(document, "a key typed over a word", "7. New one", without: "More"));
        });
    }

    private void NothingIsTracked(object document, string what, string holds, string without)
    {
        string tracking = Tracking(document);
        string now = OpenDraftDocument.Whole(document);
        Say(what + ": " + tracking + ": " + now);
        Check(now.Contains(holds, StringComparison.Ordinal) && !now.Contains(without, StringComparison.Ordinal), what + " takes the place of the old text");
        Check(tracking.EndsWith("put in 0, taken out 0", StringComparison.Ordinal), what + " is no tracked change");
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

    /// <summary>Whether Track Changes is on, and how many tracked changes Word writes in the mail's XML.</summary>
    /// <remarks>Its list of them, <c>Revisions</c>, says nothing of this: in every mail it holds one, over all of the text.</remarks>
    private static string Tracking(object document)
    {
        object? all = null;
        try
        {
            all = ((dynamic)document).Content;
            string xml = (string)((dynamic)all!).WordOpenXML;
            return string.Create(
                CultureInfo.InvariantCulture,
                $"on {(bool)((dynamic)document).TrackRevisions}, put in {Regex.Count(xml, "<w:ins ")}, taken out {Regex.Count(xml, "<w:del ")}");
        }
        finally
        {
            ComObjects.Release(all);
        }
    }
}
