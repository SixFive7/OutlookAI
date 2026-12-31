// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// A stand-in for a MailItem that has a title: another one makes it the first mail of a new thread, as it does in Outlook,
/// and its PropertyAccessor writes the two properties of the thread. Public, because it is called late-bound.
/// </summary>
public sealed class FakeMail
{
    /// <summary>What the index becomes when Outlook makes a new one.</summary>
    public const string IndexOfAnotherThread = "01DAFFFFFFFFFF00000000000000000000000000FFFF";

    private string _subject = "";

    /// <summary>The title.</summary>
    public string Subject
    {
        get => _subject;
        set
        {
            _subject = Refuses == null ? value : throw Refuses;
            ConversationTopic = value;
            ConversationIndex = IndexOfAnotherThread;
        }
    }

    /// <summary>The thread's name.</summary>
    public string? ConversationTopic { get; internal set; }

    /// <summary>The mail's place in it, in hexadecimal.</summary>
    public string? ConversationIndex { get; internal set; }

    /// <summary>Writes properties.</summary>
    public FakePropertyAccessor PropertyAccessor => new FakePropertyAccessor(this);

    internal Exception? Refuses { get; init; }

    internal bool RefusesProperties { get; init; }

    /// <summary>A stand-in for the PropertyAccessor of the mail.</summary>
    public sealed class FakePropertyAccessor
    {
        private readonly FakeMail _mail;

        internal FakePropertyAccessor(FakeMail mail) => _mail = mail;

        /// <summary>Writes one property.</summary>
        public void SetProperty(string name, object value)
        {
            if (_mail.RefusesProperties)
            {
                throw new COMException("refused", unchecked((int)0x80070005));
            }

            switch (name)
            {
                case "http://schemas.microsoft.com/mapi/proptag/0x0070001F":
                    _mail.ConversationTopic = (string)value;
                    break;
                case "http://schemas.microsoft.com/mapi/proptag/0x00710102":
                    _mail.ConversationIndex = Convert.ToHexString((byte[])value);
                    break;
                default:
                    throw new ArgumentException("no such property: " + name, nameof(name));
            }
        }
    }
}
