// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Who a draft is addressed to, of the list an AI gives in to, cc or bcc. A name cut at its comma is looked up in the address book and
/// can be somebody else, so a name with a comma stays whole, and a list that can be read in two ways makes no draft at all.
/// </summary>
public sealed class RecipientListTests
{
    [Theory]
    [InlineData("Jansen, Piet <piet@example.com>", "\"Jansen, Piet\" <piet@example.com>")]
    [InlineData("\"Jansen, Piet\" <piet@example.com>", "\"Jansen, Piet\" <piet@example.com>")]
    [InlineData("\"Jansen, Piet <piet@example.com>\"", "\"Jansen, Piet\" <piet@example.com>")]
    [InlineData("Jansen,Piet<piet@example.com>", "\"Jansen, Piet\" <piet@example.com>")]
    [InlineData("\"Jansen; Piet, of Sales\" < piet@example.com >", "\"Jansen; Piet, of Sales\" <piet@example.com>")]
    [InlineData("\"Jansen, \\\"PJ\\\" Piet\" <piet@example.com>", "\"Jansen, \\\"PJ\\\" Piet\" <piet@example.com>")]
    [InlineData("\"Jansen, Piet\"", "Jansen, Piet")]
    public void ANameWithAComma_IsOneRecipient(string list, string recipient)
    {
        Assert.Equal(recipient, Assert.Single(RecipientList.Read(list)));
    }

    [Theory]
    [InlineData("a@example.com, Jansen, Piet <piet@example.com>, b@example.com", "a@example.com|\"Jansen, Piet\" <piet@example.com>|b@example.com")]
    [InlineData("Jansen, Piet <piet@example.com>; Bakker, Kees <kees@example.com>", "\"Jansen, Piet\" <piet@example.com>|\"Bakker, Kees\" <kees@example.com>")]
    [InlineData("Jansen, Piet <piet@example.com>, Bakker, Kees <kees@example.com>", "\"Jansen, Piet\" <piet@example.com>|\"Bakker, Kees\" <kees@example.com>")]
    [InlineData("\"Jansen, Piet\" <piet@example.com>, \"Bakker, Kees\" <kees@example.com>", "\"Jansen, Piet\" <piet@example.com>|\"Bakker, Kees\" <kees@example.com>")]
    [InlineData("Piet Jansen <piet@example.com>, Kees Bakker <kees@example.com>", "Piet Jansen <piet@example.com>|Kees Bakker <kees@example.com>")]
    [InlineData("Jansen; Piet <piet@example.com>", "Jansen|Piet <piet@example.com>")]
    [InlineData("The board; Sales", "The board|Sales")]
    [InlineData("\"The board\", \"Sales\"", "The board|Sales")]
    [InlineData("a@example.com,b@example.com ,, ; c@example.com;", "a@example.com|b@example.com|c@example.com")]
    public void EveryRecipientOfAList_IsReadAsItIsWritten(string list, string recipients)
    {
        Assert.Equal(recipients, string.Join("|", RecipientList.Read(list)));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData(" ; ,")]
    public void AnEmptyList_HasNoRecipients(string? list)
    {
        Assert.Empty(RecipientList.Read(list));
    }

    [Theory]
    [InlineData("Jansen, Piet")]
    [InlineData("Jansen, Piet; b@example.com")]
    [InlineData("Jansen, piet@example.com")]
    [InlineData("piet@example.com, Jansen")]
    [InlineData("Sales, Jansen, Piet <piet@example.com>")]
    [InlineData("a@example.com, Jansen, Piet, MSc <piet@example.com>")]
    [InlineData("Jansen, \"Piet\" <piet@example.com>")]
    [InlineData("piet@example.com (Jansen, Piet)")]
    public void ACommaThatCanBeEither_IsRefused_WithTheWayToWriteIt(string list)
    {
        ArgumentException refusal = Assert.Throws<ArgumentException>(() => RecipientList.Read(list));

        Assert.Contains("part of a name or stands between two recipients", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("\"Jansen, Piet\" <piet@example.com>", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("Nothing was created or changed", refusal.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("\"Jansen, Piet <piet@example.com>", "not closed")]
    [InlineData("Piet <piet@example.com; b@example.com", "not closed")]
    [InlineData("\"Jansen, Piet\\", "not closed")]
    [InlineData("Piet <piet@example.com> Kees <kees@example.com>", "no name with one address")]
    [InlineData("piet@example.com kees@example.com", "no name with one address")]
    [InlineData("\"piet@example.com; kees@example.com\"", "no name with one address")]
    [InlineData("Piet <piet>", "no name with one address")]
    public void AListThatCannotBeRead_IsRefused(string list, string why)
    {
        Assert.Contains(why, Assert.Throws<ArgumentException>(() => RecipientList.Read(list)).Message, StringComparison.Ordinal);
    }

    /// <summary>Outlook leaves "piet@example.com &lt;piet@example.com&gt;" without an address, and takes the address alone.</summary>
    [Theory]
    [InlineData("piet@example.com <piet@example.com>")]
    [InlineData("'piet@example.com' <piet@example.com>")]
    [InlineData("<piet@example.com>")]
    [InlineData("\"piet@example.com\"")]
    public void ANameThatIsAnAddress_LeavesTheAddressAlone(string list)
    {
        Assert.Equal("piet@example.com", Assert.Single(RecipientList.Read(list)));
    }
}
