// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// What the refusal of a draft whose subject is too long has to say, for the test in this process
/// (<c>T1/DraftValidationTests</c>) and the one over the wire (<c>T3/DraftOptionsCiToolShapeTests</c>).
/// </summary>
internal static class DraftRefusals
{
    /// <summary>The refusal <paramref name="message"/> of a subject <paramref name="supplied"/> characters long.</summary>
    internal static void AssertOverlongSubjectMessage(string message, int supplied)
    {
        // The argument at fault: a draft call has several texts.
        Assert.Contains("subject", message, StringComparison.OrdinalIgnoreCase);

        // The limit, from the constant that the service uses.
        Assert.Contains(
            "max " + MailService.SubjectCharsCap.ToString(CultureInfo.InvariantCulture) + " characters",
            message,
            StringComparison.Ordinal);

        // How long the subject was, so that the AI knows how much to cut.
        Assert.Contains(
            supplied.ToString(CultureInfo.InvariantCulture) + " characters supplied",
            message,
            StringComparison.Ordinal);

        // That nothing was written, and that the same call with a shorter subject works: no need to ask the user.
        Assert.Contains("Nothing was created or changed", message, StringComparison.Ordinal);
        Assert.Contains("call again", message, StringComparison.OrdinalIgnoreCase);
    }
}
