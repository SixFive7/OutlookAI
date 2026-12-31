// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// A mail that has just come in, as Outlook's late-bound object model shows it to the code that reads what a search looks in.
/// Public, with public members, for the reason <see cref="FakeOutlookItem"/> gives.
/// </summary>
public sealed class FakeNewMail
{
    public int Class => 43;

    public FakeOutlookList Recipients { get; init; } = FakeOutlookList.Of();

    public FakePropertyAccessor PropertyAccessor { get; init; } = new();
}

/// <summary>A bounce, a receipt or a task request: it has properties like a mail, and no list of recipients.</summary>
public sealed class FakeReport
{
    public int Class => 46;

    public FakePropertyAccessor PropertyAccessor { get; init; } = new();
}

/// <summary>
/// Outlook's property accessor. It takes an array of objects and no other, hands back one that does not start at 0, and puts
/// an error number in the place of a property the item does not have.
/// </summary>
public sealed class FakePropertyAccessor
{
    /// <summary>What the item has, by a part of the property's name. An <see cref="Exception"/> is thrown for the whole call.</summary>
    public Dictionary<string, object?> Values { get; init; } = new();

    /// <summary>What stands in the place of a property the item does not have: MAPI_E_NOT_FOUND.</summary>
    public object Missing { get; init; } = unchecked((int)0x8004010F);

    public bool Refuses { get; init; }

    public int Calls { get; private set; }

    public object GetProperties(object names)
    {
        Calls++;
        if (Refuses || names.GetType() != typeof(object[]))
        {
            throw new COMException("The operation failed.", unchecked((int)0x80004005));
        }

        object[] asked = (object[])names;
        Array given = Array.CreateInstance(typeof(object), new[] { asked.Length }, new[] { 1 });
        for (int i = 0; i < asked.Length; i++)
        {
            string name = (string)asked[i];
            given.SetValue(Values.FirstOrDefault(v => name.Contains(v.Key, StringComparison.Ordinal)) is { Key: not null } found ? found.Value : Missing, i + 1);
        }

        return given;
    }

    /// <summary>One property, as a recipient's SMTP address is asked for.</summary>
    public object? GetProperty(string name)
    {
        Calls++;
        return Values.FirstOrDefault(v => name.Contains(v.Key, StringComparison.Ordinal)).Value
            ?? throw new COMException("The property is not there.", unchecked((int)0x8004010F));
    }
}

/// <summary>A recipient with properties: one in Exchange has an address of Exchange's own, and its SMTP address among them.</summary>
public sealed class FakeExchangeRecipient
{
    public FakeExchangeRecipient(string? name, string? address, string? smtpAddress)
    {
        Name = name;
        Address = address;
        PropertyAccessor = new FakePropertyAccessor();
        if (smtpAddress != null)
        {
            PropertyAccessor.Values["0x39FE001F"] = smtpAddress;
        }
    }

    public string? Name { get; }

    public string? Address { get; }

    public int Type => 1;

    public FakePropertyAccessor PropertyAccessor { get; }
}

/// <summary>A recipient whose address Outlook refuses to give.</summary>
public sealed class FakeRecipientWithoutAddress
{
    public FakeRecipientWithoutAddress(string name) => Name = name;

    public string Name { get; }

    public string Address => throw FakeOutlookItem.Refusal();

    public int Type => 1;
}

/// <summary>An attachment without a file name, as an attached mail is one: it has the name it is shown by, or refuses that too.</summary>
public sealed class FakeAttachedMail
{
    private readonly string? _shownAs;

    public FakeAttachedMail(string? shownAs)
    {
        _shownAs = shownAs;
    }

    public string FileName => throw FakeOutlookItem.Refusal();

    public string DisplayName => _shownAs ?? throw FakeOutlookItem.Refusal();

    public int Size => 1000;
}
