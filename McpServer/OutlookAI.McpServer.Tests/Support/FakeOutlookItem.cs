// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// A mail as Outlook's late-bound object model shows it, for the code that reads one: the members a send looks
/// at and no others, so the rest fails to bind as it does on an item without them. Public, with public members,
/// because the reader's dynamic calls are bound from another assembly.
/// </summary>
public sealed class FakeOutlookItem
{
    private readonly string _entryId = "00000000AA";
    private readonly string? _subject = "Order 4711";
    private readonly string? _body = "Please confirm the order.";
    private readonly string? _html = "<p>Please confirm the order.</p>";
    private int _reads;

    /// <summary>The one text Outlook refuses, by its member's name; null none.</summary>
    public string? Refuses { get; init; }

    /// <summary>The one read of the draft, counted from 1, on which it refuses; 0 is every read. A read asks the EntryID first.</summary>
    public int OnlyOnRead { get; init; }

    public string EntryID
    {
        get
        {
            _reads++;
            return _entryId;
        }

        init => _entryId = value;
    }

    public int Class { get; init; } = 43;

    /// <summary>Whether Outlook has nothing of it left to save.</summary>
    public bool Saved { get; init; } = true;

    public string? Subject
    {
        get => Text(nameof(Subject), _subject);
        init => _subject = value;
    }

    public string? Body
    {
        get => Text(nameof(Body), _body);
        init => _body = value;
    }

    public string? HTMLBody
    {
        get => Text(nameof(HTMLBody), _html);
        init => _html = value;
    }

    public FakeOutlookList Recipients { get; init; } = FakeOutlookList.Of();

    public FakeOutlookList Attachments { get; init; } = FakeOutlookList.Of();

    /// <summary>The error Outlook gives where it refuses.</summary>
    internal static COMException Refusal() => new("The operation failed.", unchecked((int)0x80004005));

    private string? Text(string member, string? value) =>
        Refuses == member && (OnlyOnRead == 0 || OnlyOnRead == _reads) ? throw Refusal() : value;
}

/// <summary>An item of another kind, which has neither recipients nor attachments: a note.</summary>
public sealed class FakeOutlookNote
{
    public int Class => 44;
}

/// <summary>One of Outlook's collections, counted from 1, that can refuse its count or one of its members.</summary>
public sealed class FakeOutlookList
{
    private readonly object[] _members;
    private int _reads;

    private FakeOutlookList(object[] members)
    {
        _members = members;
    }

    /// <summary>What Outlook refuses: 0 its count, 1 and up that member; null nothing.</summary>
    public int? Refuses { get; init; }

    /// <summary>The one read, counted from 1, on which it refuses; 0 is every read.</summary>
    public int OnlyOnRead { get; init; }

    public int Count
    {
        get
        {
            _reads++;
            Answer(0);
            return _members.Length;
        }
    }

    public object this[int index]
    {
        get
        {
            Answer(index);
            return _members[index - 1];
        }
    }

    public static FakeOutlookList Of(params object[] members) => new(members);

    /// <summary>The same members, refusing <paramref name="refuses"/>.</summary>
    public FakeOutlookList Refusing(int refuses, int onlyOnRead = 0) => new(_members) { Refuses = refuses, OnlyOnRead = onlyOnRead };

    private void Answer(int asked)
    {
        if (Refuses == asked && (OnlyOnRead == 0 || OnlyOnRead == _reads))
        {
            throw FakeOutlookItem.Refusal();
        }
    }
}

/// <summary>A recipient. It has no PropertyAccessor, so its SMTP address does not read and <c>Address</c> stands.</summary>
public sealed class FakeOutlookRecipient
{
    private readonly int _type;

    public FakeOutlookRecipient(string? name, string? address, int type = 1)
    {
        Name = name;
        Address = address;
        _type = type;
    }

    public string? Name { get; }

    public string? Address { get; }

    public int Type => RefusesType ? throw FakeOutlookItem.Refusal() : _type;

    /// <summary>Whether Outlook does not say that it is a "to", a "cc" or a "bcc".</summary>
    public bool RefusesType { get; init; }
}
