// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a draft holds above its signature and the quoted mail: <see cref="ComposeDocument.ReadDraftContent"/>.</summary>
    public readonly struct DraftContent : IEquatable<DraftContent>
    {
        /// <param name="text">The draft's text.</param>
        /// <param name="objects">Its pictures and other objects.</param>
        /// <param name="tables">Its tables.</param>
        public DraftContent(string? text, int objects, int tables)
        {
            Text = text ?? "";
            Objects = objects;
            Tables = tables;
        }

        /// <summary>The draft's text.</summary>
        public string Text { get; }

        /// <summary>Its pictures and other objects.</summary>
        public int Objects { get; }

        /// <summary>Its tables.</summary>
        public int Tables { get; }

        /// <summary>Whether a new draft would replace anything a person or the AI put there.</summary>
        public bool HasSomethingToLose
        {
            get { return Objects > 0 || Tables > 0 || !string.IsNullOrWhiteSpace(Text); }
        }

        /// <inheritdoc/>
        public bool Equals(DraftContent other)
        {
            return Objects == other.Objects && Tables == other.Tables && string.Equals(Text, other.Text, StringComparison.Ordinal);
        }

        /// <inheritdoc/>
        public override bool Equals(object? obj)
        {
            return obj is DraftContent other && Equals(other);
        }

        /// <inheritdoc/>
        public override int GetHashCode()
        {
            return (Text ?? "").Length ^ (Objects << 8) ^ (Tables << 16);
        }
    }

    /// <summary>
    /// "Draft new email" starts over, so on a draft that holds something its first press only asks, and a second press
    /// within <see cref="Window"/> runs it. An empty draft runs at once; a draft that changed in between is asked about
    /// again. A double-click is one press: its second half answers no question. "Select the best signature" asks the same
    /// way before it replaces a signature that holds something of the person's own. Pure: the caller brings the clock.
    /// </summary>
    public sealed class DraftReplacement
    {
        /// <summary>How long the question stands.</summary>
        public static readonly TimeSpan Window = TimeSpan.FromSeconds(5);

        /// <summary>What the button says while it stands.</summary>
        public const string Question = "Replace the draft? Press again";

        /// <summary>What the status line says when the signature holds something that is in none of the installed ones.</summary>
        public const string SignatureQuestion =
            "The signature in this email holds something that is in none of your installed signatures, such as words you typed. "
            + "Press the button again to replace all of it.";

        private readonly TimeSpan _doubleClick;
        private readonly TimeSpan _stands;
        private DraftContent _asked;
        private TimeSpan _askedAt;

        /// <param name="doubleClick">How far apart Windows takes two clicks for one double-click, as the person has it set.</param>
        /// <param name="stands">How long the question stands: <see cref="Window"/> when not said.</param>
        public DraftReplacement(TimeSpan doubleClick, TimeSpan? stands = null)
        {
            _doubleClick = doubleClick;
            _stands = stands ?? Window;
        }

        /// <summary>Whether the question stands.</summary>
        public bool IsAsking { get; private set; }

        /// <summary>One press; true when the action may run.</summary>
        public bool Press(TimeSpan now, DraftContent draft)
        {
            bool confirmed = IsAsking && now - _askedAt <= _stands && _asked.Equals(draft);
            if (confirmed && now - _askedAt <= _doubleClick)
                return false;
            if (confirmed || !draft.HasSomethingToLose)
            {
                Reset();
                return true;
            }

            IsAsking = true;
            _asked = draft;
            _askedAt = now;
            return false;
        }

        /// <summary>Takes the question back.</summary>
        public void Reset()
        {
            IsAsking = false;
            _asked = default;
        }
    }
}
