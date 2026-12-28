using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What a request to change a draft is given from that draft, as it stands at one moment: its text, the quoted mail
    /// below it, the signature, and the part the person selected.
    /// <para>
    /// <b>What counts as a change</b> (question 264, decided by the maintainer 2026-12-28) is what a person did to the text
    /// the answer was made for: the draft's own text and the quoted mail, which people answer inside of, and with a
    /// selection what became of it (<see cref="DraftSelection.ReadAgain"/>). The signature is no change, whatever it says now: an
    /// answer never holds one and never touches it, and Outlook and OutlookAI put signatures in by themselves. Nor is
    /// anything that is not text at all - a mail saved by itself, a spelling mark - nor blank space before and after the
    /// draft, which every answer replaces.
    /// </para>
    /// </summary>
    public sealed class DraftVersion
    {
        /// <param name="text">The draft above its signature: <see cref="ComposeDocument.ReadDraftText"/>.</param>
        /// <param name="signature">The signature's text; empty for none.</param>
        /// <param name="thread">The quoted mail's text; empty for none.</param>
        /// <param name="selected">The part of the draft the request is about; null for all of it.</param>
        public DraftVersion(string? text, string? signature, string? thread, string? selected = null)
        {
            Text = text ?? "";
            Signature = signature ?? "";
            Thread = thread ?? "";
            Selected = selected;
        }

        /// <summary>The draft's own text.</summary>
        public string Text { get; }

        /// <summary>The signature's text; empty for none.</summary>
        public string Signature { get; }

        /// <summary>The quoted mail's text; empty for none.</summary>
        public string Thread { get; }

        /// <summary>The part of the draft the request is about; null for all of it.</summary>
        public string? Selected { get; }

        /// <summary>Whether an answer made for this version still fits a draft that now reads as <paramref name="now"/>.</summary>
        public bool StillStandsIn(DraftVersion now)
        {
            return Same(Text, now.Text) && Same(Thread, now.Thread) && Same(Selected ?? "", now.Selected ?? "");
        }

        /// <summary>This version with another text for the draft.</summary>
        internal DraftVersion WithText(string text)
        {
            return new DraftVersion(text, Signature, Thread, Selected);
        }

        private static bool Same(string one, string other)
        {
            return string.Equals(one.Trim(), other.Trim(), StringComparison.Ordinal);
        }
    }
}
