// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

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
    /// a mail saved by itself or a spelling mark, nor blank space before and after the draft, which every answer replaces.
    /// </para>
    /// <para>
    /// A picture or an attachment that came, went or became another one is a change like typed words, when Claude got them,
    /// and so is another title (question 285).
    /// </para>
    /// </summary>
    public sealed class DraftVersion
    {
        /// <param name="text">The draft above its signature: <see cref="ComposeDocument.ReadDraftText"/>.</param>
        /// <param name="signature">The signature's text; empty for none.</param>
        /// <param name="thread">The quoted mail's text; empty for none.</param>
        /// <param name="selected">The part of the draft the request is about; null for all of it.</param>
        /// <param name="files">The pictures and attachments of the mail; null when Claude does not get them.</param>
        /// <param name="title">The mail's title; null when the request is not about it.</param>
        public DraftVersion(
            string? text, string? signature, string? thread, string? selected = null, IReadOnlyList<DraftSource>? files = null, DraftTitle? title = null)
        {
            Text = text ?? "";
            Signature = signature ?? "";
            Thread = thread ?? "";
            Selected = selected;
            Files = files;
            Title = title;
        }

        /// <summary>The draft's own text.</summary>
        public string Text { get; }

        /// <summary>The signature's text; empty for none.</summary>
        public string Signature { get; }

        /// <summary>The quoted mail's text; empty for none.</summary>
        public string Thread { get; }

        /// <summary>The part of the draft the request is about; null for all of it.</summary>
        public string? Selected { get; }

        /// <summary>The pictures and attachments of the mail; null when Claude does not get them.</summary>
        public IReadOnlyList<DraftSource>? Files { get; }

        /// <summary>The mail's title; null when the request is not about it.</summary>
        public DraftTitle? Title { get; }

        /// <summary>Whether an answer made for this version still fits a draft that now reads as <paramref name="now"/>.</summary>
        public bool StillStandsIn(DraftVersion now)
        {
            return Same(Text, now.Text) && Same(Thread, now.Thread) && Same(Selected ?? "", now.Selected ?? "") && HasTheFilesOf(now)
                && HasTheTitleOf(now);
        }

        /// <summary>Whether the title is that of <paramref name="now"/>.</summary>
        internal bool HasTheTitleOf(DraftVersion now)
        {
            return DraftTitle.Same(Title?.Now, now.Title?.Now);
        }

        /// <summary>Whether the pictures and attachments are those of <paramref name="now"/>.</summary>
        internal bool HasTheFilesOf(DraftVersion now)
        {
            return DraftSource.AreTheSame(Files, now.Files);
        }

        /// <summary>
        /// This version for a request that starts over: <paramref name="typed"/> in place of the draft, and the title without
        /// what Claude made of it for the old one.
        /// </summary>
        internal DraftVersion StartingOver(string typed)
        {
            return new DraftVersion(typed, Signature, Thread, Selected, Files, Title?.StartingOver());
        }

        private static bool Same(string one, string other)
        {
            return string.Equals(one.Trim(), other.Trim(), StringComparison.Ordinal);
        }
    }
}
