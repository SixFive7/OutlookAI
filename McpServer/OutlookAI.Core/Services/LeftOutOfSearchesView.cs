// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.Services
{
    /// <summary>That the user left a mailbox out of searches (question 270), where list_accounts lists it.</summary>
    public sealed class LeftOutOfSearchesView
    {
        /// <summary>Since when.</summary>
        public DateTime Since { get; set; }

        /// <summary>Why it could not be searched, as a refusal's reason word.</summary>
        public string Reason { get; set; } = string.Empty;
    }
}
