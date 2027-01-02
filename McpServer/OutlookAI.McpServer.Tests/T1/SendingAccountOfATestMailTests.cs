// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>From which account the tests' own mailer saves and sends a mail (<see cref="LiveOutlookTestMailer.SetSendingAccount"/>).</summary>
public sealed class SendingAccountOfATestMailTests
{
    [Theory]
    [InlineData("real-mailbox@example.invalid")]
    [InlineData("real-mailbox@example.invalid", "test-account@example.invalid.test", null)]
    [InlineData]
    public void WithoutTheHubsAccountInTheProfile_ItThrows_BeforeTheMailIsTouched(params string?[] addresses)
    {
        StandInProfile profile = new(addresses);
        StandInMail mail = new();

        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => LiveOutlookTestMailer.SetSendingAccount(profile, mail, Hub));

        Assert.Contains("no account with the address of the test mailbox", refused.Message, StringComparison.Ordinal);
        Assert.Equal(0, mail.Asked);
    }

    public sealed class StandInProfile(IReadOnlyList<string?> addresses)
    {
        public StandInAccounts Accounts { get; } = new(addresses);
    }

    /// <summary>Outlook's list of accounts, counted from 1.</summary>
    public sealed class StandInAccounts(IReadOnlyList<string?> addresses)
    {
        public int Count => addresses.Count;

        public StandInAccount this[int position] => new(addresses[position - 1]);
    }

    public sealed record StandInAccount(string? SmtpAddress);

    public sealed class StandInMail
    {
        public int Asked { get; private set; }

        public object? SendUsingAccount
        {
            get
            {
                Asked++;
                return null;
            }

            set => Asked++;
        }
    }
}
