// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// One live run on the Exchange VM's test account, made up, for the tests of what keeps a run to that account: the account,
/// the run's marker, the check of each item, and an item of the run.
/// </summary>
internal static class TestAccountRun
{
    public const string Hub = "test-account@example.invalid";
    public const string Marker = "oair20261008153000";
    public const string EntryId = "00000000ABCDEF0123456789ABCDEF0123456789ABCDEF0123456789ABCDEF01";

    public static readonly LiveRunItemCheck Check = new(Hub, Marker, new RecipientAllowlist(new[] { Hub }));
    public static readonly string Subject = LiveOutlookTestMailer.SubjectTag + " p4" + Marker + " seed";
}
