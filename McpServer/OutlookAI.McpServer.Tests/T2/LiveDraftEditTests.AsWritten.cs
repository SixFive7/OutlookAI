// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What a write leaves for a person to see, asked of Word itself: text that was hidden in the AI's HTML shows, text above a
/// signature that runs from right to left does so too, and a signature with nothing in it takes nothing along when it goes.
/// </summary>
public sealed partial class LiveDraftEditTests
{
    /// <summary>Word's colour for a letter or a cell that has none of its own.</summary>
    private const int Automatic = -16777216;

    private const int White = 0xFFFFFF;

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void WhatWasHiddenInTheHtml_ShowsInTheDraft_AndNoFieldIsMadeOfItsText()
    {
        string[] words = { "Undisplayed", "Unprinted", "Unsized", "Unseen", "Columnhead", "Coded" };
        WithDraft(
            "hidden", "none",
            "<p>Plain</p><p style=\"display:none\">Undisplayed</p><p><span style=\"mso-hide:all\">Unprinted</span></p><p style=\"font-size:0\">Unsized</p>"
                + "<p><span style=\"color:#ffffff\">Unseen</span></p>"
                + "<table border=\"1\"><thead style=\"background:#203864\"><tr><th style=\"color:white\">Columnhead</th></tr></thead><tbody><tr><td>x</td></tr></tbody></table>"
                + "<p><span style=\"mso-element:field-begin\"></span> AUTHOR <span style=\"mso-element:field-separator\"></span>Coded<span style=\"mso-element:field-end\"></span></p>",
            draft => In(draft, document =>
            {
                Say("the draft: " + OpenDraftDocument.Whole(document));
                foreach (string word in words)
                {
                    (int start, int end) = OpenDraftDocument.Find(document, word);
                    (int hidden, double size, int ink, int paper) = LookOf(document, start, end);
                    Say($"{word}: hidden {hidden} size {size} ink {ink:X} paper {paper:X}");
                    Check(hidden == 0, word + " is not hidden");
                    Check(size >= 5, word + " has a size that can be read");
                    Check(ink != White || (paper != White && paper != Automatic), word + " is not white on white");
                }

                int fields = WordRange.CountOf((object)((dynamic)document).Fields);
                Check(fields == 0, "no field is made: " + fields);
            }));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void TextAboveASignatureFromRightToLeft_RunsThatWayToo()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        WithDraft("rtl", signature.Name, "<p>Line one</p>", draft => In(draft, document =>
        {
            int signatureStart = ComposeDocument.FindDraftEnd(document);
            Each(document, signatureStart, WordRange.GetDocumentEnd(document), paragraph => paragraph.ReadingOrder = 0);
            Say("the signature, from right to left: " + Directions(document));

            (bool inserted, string? error) = ComposeDocument.WriteDraftText(document, "Line two", DraftTextLayout.LineBreaks);

            Check(inserted, "the text goes in: " + (error ?? "no error"));
            Say("with the new text: " + Directions(document));
            int end = OpenDraftDocument.Find(document, "Line two").End;
            Each(document, 0, end, paragraph => Check((int)paragraph.ReadingOrder == 0, "the new text runs from right to left"));
        }));
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void ASignatureWithNothingInIt_TakesNothingAlong_WhenItIsTakenOut()
    {
        string empty = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-empty-" + Marker + ".htm");
        File.WriteAllText(empty, "<html><body></body></html>");
        try
        {
            WithDraft("empty-signature", "none", "<p>Line one</p><p>Line two</p>", draft => In(draft, document =>
            {
                // Word makes an empty paragraph of it, which is then the signature and goes with it.
                (bool applied, string? error) = ComposeDocument.ApplySignature(document, empty);
                Say($"an empty signature put in: {applied}, {error ?? "no error"}");
                Check(applied || error == ComposeDocument.SignatureFileEmpty, "the file goes in, or is said to hold nothing");
                ItGoesAlone(document, "the empty signature");

                // And a mark with nothing at all in it, in front of the first letter.
                WithRange(document, 0, 0, at =>
                {
                    dynamic marks = at.Bookmarks;
                    ComObjects.Release((object)marks.Add(ComposeDocument.SignatureBookmark, at));
                    ComObjects.Release((object)marks);
                });
                ItGoesAlone(document, "a mark with nothing in it");

                // What the product guards against: Word's own answer to deleting a range with nothing in it.
                Delete(document, 0, 0);
                Say("Word, told to delete nothing at the start: " + OpenDraftDocument.Escaped(WordRange.ReadWholeText(document)));
            }));
        }
        finally
        {
            File.Delete(empty);
        }
    }

    /// <summary>Takes the signature out, which has to take its mark and its own characters along and no others.</summary>
    private void ItGoesAlone(object document, string what)
    {
        string with = WordRange.ReadWholeText(document);
        Say(what + ": " + OpenDraftDocument.Whole(document));
        object bookmarks = ((dynamic)document).Bookmarks;
        try
        {
            ((dynamic)bookmarks).ShowHidden = true;
            bool marked = ComposeDocument.HasItsOwnSignature(bookmarks);
            Check(marked, what + " has its mark");
            (int start, int end) = marked ? ComposeDocument.BookmarkSpan(bookmarks, ComposeDocument.SignatureBookmark) : (0, 0);

            (bool ok, bool removed, string? error) = ComposeDocument.RemoveSignature(document);

            Say("without it: " + OpenDraftDocument.Whole(document));
            Check(ok && removed, what + " is taken out: " + (error ?? "no error"));
            Check(!ComposeDocument.HasItsOwnSignature(bookmarks), what + " leaves no mark");
            Check(WordRange.ReadWholeText(document) == with.Remove(start, end - start), "no character goes with " + what);
        }
        finally
        {
            ComObjects.Release(bookmarks);
        }
    }

    private static (int Hidden, double Size, int Ink, int Paper) LookOf(object document, int start, int end)
    {
        object? range = null;
        object? font = null;
        object? shading = null;
        try
        {
            range = ((dynamic)document).Range(start, end);
            font = ((dynamic)range!).Font;
            shading = ((dynamic)range).Shading;
            return ((int)((dynamic)font!).Hidden, (double)((dynamic)font).Size, (int)((dynamic)font).Color, (int)((dynamic)shading!).BackgroundPatternColor);
        }
        finally
        {
            ComObjects.Release(shading);
            ComObjects.Release(font);
            ComObjects.Release(range);
        }
    }

    /// <summary>Does <paramref name="work"/> on every paragraph that <c>[start, end)</c> touches.</summary>
    private static void Each(object document, int start, int end, Action<dynamic> work)
    {
        object? range = null;
        object? paragraphs = null;
        try
        {
            range = ((dynamic)document).Range(start, end);
            paragraphs = ((dynamic)range!).Paragraphs;
            int count = (int)((dynamic)paragraphs!).Count;
            for (int i = 1; i <= count; i++)
            {
                object? paragraph = null;
                try
                {
                    paragraph = ((dynamic)paragraphs).Item(i);
                    work(paragraph!);
                }
                finally
                {
                    ComObjects.Release(paragraph);
                }
            }
        }
        finally
        {
            ComObjects.Release(paragraphs);
            ComObjects.Release(range);
        }
    }

    private static string Directions(object document)
    {
        List<string> shown = new();
        Each(document, 0, WordRange.GetDocumentEnd(document), paragraph => shown.Add("order " + (int)paragraph.ReadingOrder + " side " + (int)paragraph.Alignment));
        return string.Join(" / ", shown);
    }
}
