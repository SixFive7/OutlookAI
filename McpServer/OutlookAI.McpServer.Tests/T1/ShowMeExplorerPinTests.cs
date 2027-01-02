// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The window that <c>goto_folder</c> shows must never be the pin.
/// <para>
/// The pin is an Explorer that is not displayed, on the default Inbox, and it keeps Outlook running. On Office LTSC 2024
/// (16.0.17932) <c>Explorers.Add</c> on a folder that such an Explorer shows returns that same Explorer, and the count stays as it
/// was; on another folder it makes a new one. So a plain Add for the Inbox would put the pin on the screen, and a user who
/// closes it would end Outlook. <see cref="ComposeSurface.AddShowMeExplorer"/> keeps that from happening. The fakes here behave
/// as that version does or, without <see cref="FakeExplorers.DedupeByFolder"/>, as an Outlook that always makes a new one.
/// </para>
/// </summary>
public sealed class ShowMeExplorerPinTests
{
    [Fact]
    public void OnTheLtsc2024Shape_AShowMeCallForThePinnedFolder_GetsANewExplorer_NeverThePin()
    {
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeFolder top = new FakeFolder("top folder");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(inbox), out string? pinError);
        try
        {
            Assert.Null(pinError);
            Assert.True(ComposeSurface.IsPin(pin), "the fake pin must be registered the way the product registers one");

            object? shown = ComposeSurface.AddShowMeExplorer(
                f => explorers.Add(f, 0), () => explorers.Count, inbox, () => top, out bool rerouted, out string? error);

            Assert.Null(error);
            Assert.NotNull(shown);
            Assert.NotSame(pin, shown);
            Assert.False(ComposeSurface.IsPin(shown));
            Assert.True(rerouted, "the caller must be told to navigate the window back to the folder asked for");
            Assert.Same(top, ((FakeExplorer)shown!).Folder);
            Assert.Equal(2, explorers.Count);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void Control_WithoutTheGuard_TheLtsc2024ShapeHandsBackThePin()
    {
        // A plain Add on the pinned folder gives the pin, so the fakes do show the fault that the test above looks for.
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(inbox), out _);
        try
        {
            object plain = explorers.Add(inbox, 0);
            Assert.Same(pin, plain);
            Assert.True(ComposeSurface.IsPin(plain));
            Assert.Equal(1, explorers.Count);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void OnTheOlderShape_AddMakesANewExplorer_SoNothingIsRerouted()
    {
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = false };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(inbox), out _);
        int alternateCalls = 0;
        try
        {
            object? shown = ComposeSurface.AddShowMeExplorer(
                f => explorers.Add(f, 0),
                () => explorers.Count,
                inbox,
                () => { alternateCalls++; return new FakeFolder("top folder"); },
                out bool rerouted,
                out string? error);

            Assert.Null(error);
            Assert.False(rerouted);
            Assert.NotSame(pin, shown);
            Assert.Same(inbox, ((FakeExplorer)shown!).Folder);
            Assert.Equal(0, alternateCalls);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void AnotherFolder_GetsItsOwnExplorer_OnTheLtsc2024ShapeToo()
    {
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeFolder sent = new FakeFolder("Sent Items");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(inbox), out _);
        try
        {
            object? shown = ComposeSurface.AddShowMeExplorer(
                f => explorers.Add(f, 0), () => explorers.Count, sent, () => new FakeFolder("top folder"), out bool rerouted, out string? error);

            Assert.Null(error);
            Assert.False(rerouted);
            Assert.Same(sent, ((FakeExplorer)shown!).Folder);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void AnExistingExplorerThePinRegistryDoesNotKnow_IsCaughtByTheCount()
    {
        // The pin of another server's session has another pointer here, so this registry does not know it, and the count has to
        // show it.
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeFolder top = new FakeFolder("top folder");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object unregistered = explorers.Add(inbox, 0);
        Assert.False(ComposeSurface.IsPin(unregistered));

        object? shown = ComposeSurface.AddShowMeExplorer(
            f => explorers.Add(f, 0), () => explorers.Count, inbox, () => top, out bool rerouted, out string? error);

        Assert.Null(error);
        Assert.True(rerouted);
        Assert.NotSame(unregistered, shown);
        Assert.Same(top, ((FakeExplorer)shown!).Folder);
    }

    [Fact]
    public void NoAlternateFolder_IsAnError_AndThePinIsNeverReturned()
    {
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(inbox), out _);
        try
        {
            object? shown = ComposeSurface.AddShowMeExplorer(
                f => explorers.Add(f, 0), () => explorers.Count, inbox, () => null, out bool rerouted, out string? error);

            Assert.Null(shown);
            Assert.False(rerouted);
            Assert.Contains("already existed", error, StringComparison.Ordinal);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void AnAlternateThatAlsoComesBackExisting_IsAnError()
    {
        FakeFolder inbox = new FakeFolder("Inbox");
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(inbox), out _);
        try
        {
            object? shown = ComposeSurface.AddShowMeExplorer(
                f => explorers.Add(f, 0), () => explorers.Count, inbox, () => inbox, out bool rerouted, out string? error);

            Assert.Null(shown);
            Assert.False(rerouted);
            Assert.Contains("every folder tried", error, StringComparison.Ordinal);
            Assert.Equal(1, explorers.Count);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void TheShowMePath_AddsItsExplorerOnlyThroughTheGuard_AndNavigatesARerouteBack()
    {
        string source = File.ReadAllText(Path.GetFullPath(Path.Combine(
            RepoPaths.TestProjectDir(), "..", "OutlookAI.Core", "Com", "OutlookComSession.cs")));
        int start = source.IndexOf("private object? EnsureVisibleExplorer(", StringComparison.Ordinal);
        Assert.True(start >= 0, "EnsureVisibleExplorer not found - this test has stopped proving anything");
        int end = source.IndexOf("\n        /// <summary>", start, StringComparison.Ordinal);
        string body = source.Substring(start, (end > start ? end : source.Length) - start);

        Assert.Contains("ComposeSurface.AddShowMeExplorer(", body, StringComparison.Ordinal);
        Assert.DoesNotContain(".Add(folderToShow", body, StringComparison.Ordinal);
        Assert.Contains("if (rerouted)", body, StringComparison.Ordinal);
        Assert.Contains(".CurrentFolder = target", body, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ fakes (public: the product binds them dynamically)

    /// <summary>A folder; compared by reference, as Outlook compares the folder an Explorer shows.</summary>
    public sealed class FakeFolder
    {
        public FakeFolder(string name)
        {
            Name = name;
        }

        public string Name { get; }
    }

    /// <summary>An Explorer and the folder it was added on.</summary>
    public sealed class FakeExplorer
    {
        public FakeExplorer(FakeFolder folder)
        {
            Folder = folder;
        }

        public FakeFolder Folder { get; }
    }

    /// <summary>
    /// <c>Explorers</c>. With <see cref="DedupeByFolder"/>, as on Office LTSC 2024, an Add on a folder that an Explorer already shows
    /// returns that Explorer.
    /// </summary>
    public sealed class FakeExplorers
    {
        private readonly List<FakeExplorer> _all = new List<FakeExplorer>();

        public bool DedupeByFolder { get; set; }

        public int Count => _all.Count;

        public object Add(object folder, int displayMode)
        {
            FakeFolder f = (FakeFolder)folder;
            if (DedupeByFolder)
            {
                FakeExplorer? existing = _all.FirstOrDefault(e => ReferenceEquals(e.Folder, f));
                if (existing != null)
                {
                    return existing;
                }
            }

            FakeExplorer created = new FakeExplorer(f);
            _all.Add(created);
            return created;
        }
    }

    /// <summary><c>Application</c>, as far as <see cref="ComposeSurface.TryPinProcess"/> reads it.</summary>
    public sealed class FakeApplication
    {
        public FakeApplication(FakeExplorers explorers)
        {
            Explorers = explorers;
        }

        public FakeExplorers Explorers { get; }
    }

    /// <summary><c>NameSpace</c>, as far as <see cref="ComposeSurface.TryPinProcess"/> reads it.</summary>
    public sealed class FakeNamespace
    {
        private readonly FakeFolder _inbox;

        public FakeNamespace(FakeFolder inbox)
        {
            _inbox = inbox;
        }

        public object GetDefaultFolder(int folderType)
        {
            return folderType == SpecialFolders.OlFolderInbox
                ? _inbox
                : throw new InvalidOperationException("the fake has an Inbox only");
        }
    }
}
