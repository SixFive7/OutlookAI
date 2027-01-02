// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What Outlook is asked before it makes a reply or a forward (<see cref="KeptComposeWindow"/>): two empty mails, open at once
/// and closed unsaved, and three when the kept window is still there after two. That this keeps Outlook from crashing was
/// measured with a real Outlook and is not shown here.
/// </summary>
public sealed class KeptComposeWindowTests
{
    [Fact]
    public void TwoEmptyMails_AreOpenAtOnce_AndClosedUnsaved()
    {
        StandInOutlook outlook = new();

        KeptComposeWindow.Renew(outlook);

        Assert.Equal(new[] { "mail 1 plain", "mail 1 open", "mail 2 plain", "mail 2 open", "mail 2 closed 1", "mail 1 closed 1" }, outlook.Said);
    }

    /// <summary>The desktop's window stands in for a kept window that is still there after the two.</summary>
    [Fact]
    public void WhenTheKeptWindowIsStillThere_ThreeAreOpenAtOnce()
    {
        StandInOutlook outlook = new() { KeptWindow = GetDesktopWindow() };

        KeptComposeWindow.Renew(outlook);

        Assert.Equal(
            new[]
            {
                "mail 1 plain", "mail 1 open", "mail 2 plain", "mail 2 open", "mail 2 closed 1", "mail 1 closed 1",
                "mail 3 plain", "mail 3 open", "mail 4 plain", "mail 4 open", "mail 5 plain", "mail 5 open",
                "mail 4 closed 1", "mail 3 closed 1", "mail 5 closed 1",
            },
            outlook.Said);
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetDesktopWindow();

    /// <summary>
    /// The reply is made all the same, so nothing is thrown, and no window is left behind. Where it was not seen which window was
    /// kept, nobody knows that it is gone, so the three are opened too.
    /// </summary>
    [Theory]
    [InlineData(
        "mail 1 open", "mail 1 plain", "mail 1 open",
        "mail 2 plain", "mail 2 open", "mail 3 plain", "mail 3 open", "mail 4 plain", "mail 4 open", "mail 3 closed 1", "mail 2 closed 1", "mail 4 closed 1")]
    [InlineData(
        "mail 2 plain", "mail 1 plain", "mail 1 open", "mail 2 plain", "mail 1 closed 1",
        "mail 3 plain", "mail 3 open", "mail 4 plain", "mail 4 open", "mail 5 plain", "mail 5 open", "mail 4 closed 1", "mail 3 closed 1", "mail 5 closed 1")]
    [InlineData(
        "mail 2 open", "mail 1 plain", "mail 1 open", "mail 2 plain", "mail 2 open", "mail 1 closed 1",
        "mail 3 plain", "mail 3 open", "mail 4 plain", "mail 4 open", "mail 5 plain", "mail 5 open", "mail 4 closed 1", "mail 3 closed 1", "mail 5 closed 1")]
    [InlineData("mail 2 closed 1", "mail 1 plain", "mail 1 open", "mail 2 plain", "mail 2 open", "mail 2 closed 1", "mail 1 closed 1")]
    public void WhatOutlookRefuses_IsLeft_AndEveryOpenWindowIsClosed(string refused, params string[] said)
    {
        StandInOutlook outlook = new() { Refuses = refused };

        KeptComposeWindow.Renew(outlook);

        Assert.Equal(said, outlook.Said);
    }

    // Public: the product binds them dynamically.

    public sealed class StandInOutlook
    {
        private int _made;

        internal List<string> Said { get; } = new();

        internal string? Refuses { get; init; }

        /// <summary>The window the first mail opens in: one that no longer exists, unless a test says otherwise.</summary>
        internal IntPtr KeptWindow { get; init; } = new(0x7FFF_FFF0);

        public object CreateItem(int itemType)
        {
            Assert.Equal(0, itemType); // olMailItem
            return new StandInMail(this, "mail " + ++_made);
        }

        internal void Say(string what)
        {
            Said.Add(what);
            if (what == Refuses)
            {
                throw new COMException("refused", unchecked((int)0x80004005));
            }
        }
    }

    public sealed class StandInMail
    {
        private readonly StandInOutlook _outlook;
        private readonly string _name;

        internal StandInMail(StandInOutlook outlook, string name)
        {
            _outlook = outlook;
            _name = name;
        }

        public int BodyFormat
        {
            set => _outlook.Say(_name + (value == 1 ? " plain" : " of format " + value));
        }

        public object GetInspector
        {
            get
            {
                _outlook.Say(_name + " open");
                return new StandInWindow(_outlook, _name);
            }
        }
    }

    public sealed class StandInWindow : NativeWindows.IOleWindow
    {
        private readonly StandInOutlook _outlook;
        private readonly string _name;

        internal StandInWindow(StandInOutlook outlook, string name)
        {
            _outlook = outlook;
            _name = name;
        }

        public void Close(int saveMode) => _outlook.Say(_name + " closed " + saveMode);

        public int GetWindow(out IntPtr phwnd)
        {
            phwnd = _name == "mail 1" ? _outlook.KeptWindow : IntPtr.Zero;
            return 0;
        }

        public int ContextSensitiveHelp(bool enterMode) => 0;
    }
}
