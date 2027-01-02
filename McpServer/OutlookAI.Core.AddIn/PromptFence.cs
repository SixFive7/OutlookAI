// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Marks where a text of somebody else's begins and ends in a prompt. Pure.</summary>
    public static class PromptFence
    {
        /// <summary>Adds <paramref name="content"/> between two lines that no text can hold by itself, because they are new every time.</summary>
        public static void Append(StringBuilder prompt, string? content)
        {
            string fence = "---CONTENT-" + Guid.NewGuid().ToString("N").Substring(0, 12) + "---";
            prompt.AppendLine(fence);
            prompt.AppendLine(content);
            prompt.AppendLine(fence);
        }
    }
}
