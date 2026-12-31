// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>When a mail's window that just opened gets its pane: <see cref="PaneForNewWindow"/>.</summary>
public sealed class PaneForNewWindowTests
{
    private bool _shows;
    private bool _works = true;
    private int _tried;

    private PaneForNewWindow Opened() => new(() => _shows, () =>
    {
        _tried++;
        return _works;
    });

    [Fact]
    public void AWindowThatBecomesActive_GetsItsPaneAtOnce_AndOnce()
    {
        PaneForNewWindow window = Opened();

        window.Activated();
        _shows = true;
        window.Look();
        window.Activated();

        Assert.True(window.IsDone);
        Assert.Equal(1, _tried);
    }

    [Fact]
    public void AWindowOutlookNeverCallsActive_GetsItsPaneOnceItShows()
    {
        PaneForNewWindow window = Opened();

        window.Look();
        Assert.Equal(0, _tried);
        Assert.False(window.IsDone);

        _shows = true;
        window.Look();
        window.Look();
        Assert.Equal(1, _tried);
        Assert.True(window.IsDone);
    }

    [Fact]
    public void AWindowThatStaysHidden_GetsNoPane()
    {
        PaneForNewWindow window = Opened();

        for (int i = 0; i < 100; i++)
        {
            window.Look();
        }

        window.Closed();
        _shows = true;
        window.Look();
        window.Activated();

        Assert.True(window.IsDone);
        Assert.Equal(0, _tried);
    }

    [Fact]
    public void AWindowThatIsLookedAtOrActivatedWhileItsPaneIsMade_GetsOne()
    {
        _shows = true;
        int made = 0;
        PaneForNewWindow? window = null;
        window = new PaneForNewWindow(() => _shows, () =>
        {
            made++;
            window!.Look();
            window.Activated();
            return true;
        });

        window.Look();

        Assert.Equal(1, made);
        Assert.True(window.IsDone);
    }

    [Fact]
    public void AWindowThatClosesWhileItsPaneFails_IsDoneWith()
    {
        PaneForNewWindow? window = null;
        window = new PaneForNewWindow(() => true, () =>
        {
            window!.Closed();
            return false;
        });

        window.Activated();

        Assert.True(window.IsDone);
    }

    [Fact]
    public void APaneThatCouldNotBeMade_IsTriedAgain()
    {
        PaneForNewWindow window = Opened();
        _works = false;
        _shows = true;

        window.Activated();
        Assert.False(window.IsDone);

        _works = true;
        window.Look();
        Assert.True(window.IsDone);
        Assert.Equal(2, _tried);
    }

    [Fact]
    public void APaneThatNeverCanBeMade_IsGivenUp()
    {
        PaneForNewWindow window = Opened();
        _works = false;
        _shows = true;

        for (int i = 0; i < 100; i++)
        {
            window.Look();
        }

        Assert.True(window.IsDone);
        Assert.Equal(PaneForNewWindow.MostTries, _tried);
    }
}
