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
    private readonly FakeFolder _inbox = new("Inbox");
    private readonly FakeFolder _top = new("top folder");

    [Fact]
    public void OnTheLtsc2024Shape_AShowMeCallForThePinnedFolder_GetsANewExplorer_NeverThePin()
    {
        WithThePin(dedupe: true, (explorers, pin) =>
        {
            FakeExplorer? shown = Shown(explorers, _inbox, () => _top, out bool rerouted, out string? error);

            Assert.Null(error);
            Assert.NotNull(shown);
            Assert.NotSame(pin, shown);
            Assert.False(ComposeSurface.IsPin(shown));
            Assert.True(rerouted, "the caller must be told to navigate the window back to the folder asked for");
            Assert.Same(_top, shown.Folder);
            Assert.Equal(2, explorers.Count);
        });
    }

    [Fact]
    public void Control_WithoutTheGuard_TheLtsc2024ShapeHandsBackThePin()
    {
        // A plain Add on the pinned folder gives the pin, so the fakes do show the fault that the test above looks for.
        WithThePin(dedupe: true, (explorers, pin) =>
        {
            Assert.Same(pin, explorers.Add(_inbox, 0));
            Assert.Equal(1, explorers.Count);
        });
    }

    [Fact]
    public void OnTheOlderShape_AddMakesANewExplorer_SoNothingIsRerouted()
    {
        WithThePin(dedupe: false, (explorers, pin) =>
        {
            int alternateCalls = 0;
            FakeExplorer? shown = Shown(explorers, _inbox, () => { alternateCalls++; return _top; }, out bool rerouted, out string? error);

            Assert.Null(error);
            Assert.False(rerouted);
            Assert.NotSame(pin, shown);
            Assert.Same(_inbox, shown!.Folder);
            Assert.Equal(0, alternateCalls);
        });
    }

    [Fact]
    public void AnotherFolder_GetsItsOwnExplorer_OnTheLtsc2024ShapeToo()
    {
        WithThePin(dedupe: true, (explorers, _) =>
        {
            var sent = new FakeFolder("Sent Items");
            FakeExplorer? shown = Shown(explorers, sent, () => _top, out bool rerouted, out string? error);

            Assert.Null(error);
            Assert.False(rerouted);
            Assert.Same(sent, shown!.Folder);
        });
    }

    [Fact]
    public void AnExistingExplorerThePinRegistryDoesNotKnow_IsCaughtByTheCount()
    {
        // The pin of another server's session has another pointer here, so this registry does not know it, and the count has to
        // show it.
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = true };
        object unregistered = explorers.Add(_inbox, 0);
        Assert.False(ComposeSurface.IsPin(unregistered));

        FakeExplorer? shown = Shown(explorers, _inbox, () => _top, out bool rerouted, out string? error);

        Assert.Null(error);
        Assert.True(rerouted);
        Assert.NotSame(unregistered, shown);
        Assert.Same(_top, shown!.Folder);
    }

    [Theory]
    [InlineData(false, "already existed")]
    [InlineData(true, "every folder tried")]
    public void WithoutAnotherFolderThatIsNew_ItIsAnError_AndThePinIsNeverReturned(bool thePinnedOneAgain, string said)
    {
        WithThePin(dedupe: true, (explorers, _) =>
        {
            FakeExplorer? shown = Shown(explorers, _inbox, () => thePinnedOneAgain ? _inbox : null, out bool rerouted, out string? error);

            Assert.Null(shown);
            Assert.False(rerouted);
            Assert.Contains(said, error, StringComparison.Ordinal);
            Assert.Equal(1, explorers.Count);
        });
    }

    private static FakeExplorer? Shown(FakeExplorers explorers, FakeFolder asked, Func<FakeFolder?> alternate, out bool rerouted, out string? error) =>
        (FakeExplorer?)ComposeSurface.AddShowMeExplorer(f => explorers.Add(f, 0), () => explorers.Count, asked, alternate, out rerouted, out error);

    /// <summary>Runs <paramref name="test"/> while the Inbox is pinned, as the product pins it.</summary>
    private void WithThePin(bool dedupe, Action<FakeExplorers, object> test)
    {
        FakeExplorers explorers = new FakeExplorers { DedupeByFolder = dedupe };
        object? pin = ComposeSurface.TryPinProcess(new FakeApplication(explorers), new FakeNamespace(_inbox), out string? error);
        try
        {
            Assert.Null(error);
            Assert.True(ComposeSurface.IsPin(pin), "the fake pin must be registered the way the product registers one");
            test(explorers, pin!);
        }
        finally
        {
            ComposeSurface.ForgetPin(pin);
        }
    }

    [Fact]
    public void TheShowMePath_AddsItsExplorerOnlyThroughTheGuard_AndNavigatesARerouteBack()
    {
        const string session = "McpServer/OutlookAI.Core/Com/OutlookComSession";
        string body = SourceText.MemberBody(SourceText.Lines(SourceText.OfType(session)), "private object? EnsureVisibleExplorer(", "        ", session);

        Assert.Contains("ComposeSurface.AddShowMeExplorer(", body, StringComparison.Ordinal);
        Assert.Equal(1, SourceText.Count(body, ".Add("));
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
