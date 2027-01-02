// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>What <c>fix_search</c> was asked.</summary>
    public sealed class SearchFixRequest
    {
        /// <summary>Which repair (<see cref="SearchFixNames"/>).</summary>
        public string? Fix { get; set; }

        /// <summary>The mailbox, by its storeId.</summary>
        public string? StoreId { get; set; }

        /// <summary>The folder, by its folderId.</summary>
        public string? FolderId { get; set; }

        /// <summary>The user's own words, when they told the agent up front to repair without asking.</summary>
        public string? UserDirection { get; set; }

        /// <summary>The code the answer gave that held this call back once (<see cref="HeldBackOnce"/>).</summary>
        public string? HeldBackCode { get; set; }

        /// <summary>That another repair exists and the user refused it, or it could not be done.</summary>
        public bool OtherFixRefused { get; set; }

        /// <summary>Takes a mailbox that was left out back.</summary>
        public bool Undo { get; set; }
    }

    /// <summary>What a repair would do now, looked up by the repair itself and not taken from the caller.</summary>
    public sealed class SearchFixPlan
    {
        /// <summary>What it is about - a mailbox, a folder, this PC. The same call is the one with the same target.</summary>
        public string Target { get; set; } = string.Empty;

        /// <summary>
        /// The state the plan was made in, with what tells this occasion from the next one: with another state it is another call,
        /// and held back anew.
        /// </summary>
        public string State { get; set; } = string.Empty;

        /// <summary>What would happen, in sentences for the user.</summary>
        public string WhatHappens { get; set; } = string.Empty;

        /// <summary>The mails it is about, where it is about mails.</summary>
        public IReadOnlyList<MissingMailView>? Mails { get; set; }

        /// <summary>False for a repair that only takes an earlier one back: it is done at once, and not held back.</summary>
        public bool NeedsYes { get; set; } = true;

        /// <summary>
        /// Whether it is held back once also with the user's words: what would happen is more than those words can have been about.
        /// </summary>
        public bool AlwaysAsks { get; set; }
    }

    /// <summary>What a repair did.</summary>
    public sealed class SearchFixOutcome
    {
        /// <summary>The repair.</summary>
        public string Fix { get; set; } = string.Empty;

        /// <summary><c>done</c>: it was carried out. <c>partly_done</c>: some of it was.</summary>
        public string Status { get; set; } = string.Empty;

        /// <summary>What happened.</summary>
        public string Message { get; set; } = string.Empty;

        /// <summary>What <c>move_mail</c> needs to put each moved mail back.</summary>
        public IReadOnlyList<SearchFixMovedMail>? Moved { get; set; }

        /// <summary>What an agent should do next.</summary>
        public IReadOnlyList<string>? Advice { get; set; }

        /// <summary>The user's words it was carried out on, as the audit log keeps them. The frame sets it.</summary>
        public string? UserDirection { get; set; }
    }

    /// <summary>One mail a repair moved.</summary>
    public sealed class SearchFixMovedMail
    {
        /// <summary>Its id where it is now.</summary>
        public string? Id { get; set; }

        /// <summary>Its subject.</summary>
        public string? Subject { get; set; }

        /// <summary>The folder it stood in, by its folderId.</summary>
        public string? FromFolderId { get; set; }

        /// <summary>Why it was not moved, or what went wrong after it was; null when all went well.</summary>
        public string? Error { get; set; }

        /// <summary>Whether it is known to have moved.</summary>
        internal bool HasMoved { get; set; }
    }

    /// <summary>One repair of <c>fix_search</c>. The frame holds it back once and writes the audit log; a repair does neither.</summary>
    internal interface ISearchFix
    {
        /// <summary>Its name (<see cref="SearchFixNames"/>).</summary>
        string Name { get; }

        /// <summary>Looks at how things are now and says what it would do. Throws <see cref="SearchFixRefusedException"/> when it does not fit.</summary>
        SearchFixPlan Plan(SearchFixRequest request);

        /// <summary>Does what <paramref name="plan"/>, made a moment before, says.</summary>
        SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan);
    }

    /// <summary>
    /// Thrown when <c>fix_search</c> does not do what it was asked. Nothing was changed. The message is written to be passed on as it stands.
    /// </summary>
    public sealed class SearchFixRefusedException : Exception, IKnownFailure
    {
        /// <summary>Creates the refusal.</summary>
        public SearchFixRefusedException(string reason, string message, SearchFixOffer? instead = null)
            : base(message)
        {
            Reason = reason;
            Instead = instead;
        }

        /// <summary>A word to branch on.</summary>
        public string Reason { get; }

        /// <summary>The repair to offer instead; null when there is none.</summary>
        public SearchFixOffer? Instead { get; }

        /// <inheritdoc />
        public FailureAnswer Answer => new FailureAnswer("FixRefused", null, reason: Reason);

        /// <summary>See <see cref="SearchRefusal.Waits"/>: the repair looks again after these before it refuses.</summary>
        internal IReadOnlyList<SearchWait> Waits { get; set; } = Array.Empty<SearchWait>();
    }
}
