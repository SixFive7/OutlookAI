// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.Com
{
    /// <summary>What a person knows a draft's parts by, for a message about one. Names, never anything a draft holds.</summary>
    internal static class DraftPart
    {
        internal const string Text = "text";

        internal const string Signature = "signature";

        internal const string Quote = "quoted mail";

        internal const string Subject = "subject";

        internal const string Recipients = "recipients";

        internal const string Attachments = "attachments";

        internal const string Importance = "importance";

        internal const string ReadReceipt = "read receipt";
    }
}
