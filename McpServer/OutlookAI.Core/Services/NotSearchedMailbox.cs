// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Services
{
    /// <summary>A mailbox an answer does not cover because the user left it out of searches (question 270).</summary>
    public sealed class NotSearchedMailbox
    {
        /// <summary>Its name in Outlook.</summary>
        public string Store { get; set; } = string.Empty;

        /// <summary>Its ID.</summary>
        public string? StoreId { get; set; }

        /// <summary>Why it could not be searched, as a refusal's reason word.</summary>
        public string Reason { get; set; } = string.Empty;

        /// <summary>Since when it is left out.</summary>
        public DateTime Since { get; set; }
    }
}
