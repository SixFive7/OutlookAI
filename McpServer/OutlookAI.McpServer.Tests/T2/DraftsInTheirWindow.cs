// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The drafts that a live test works on in their own windows: made, worked in, closed without saving and deleted. What is not
/// as it should be is written down and told at the end, and so is a step that Outlook refuses, so that one run shows all of it.
/// </summary>
internal sealed class DraftsInTheirWindow
{
    private readonly LiveDraftsFixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly string _test;
    private readonly string _prefix;
    private readonly List<string> _wrong = new();
    private int _depth;

    /// <param name="fixture">The collection's fixture, which names the hub and the run's marker.</param>
    /// <param name="output">The test's output.</param>
    /// <param name="test">The test class, to name the line of it where Outlook refused a step.</param>
    /// <param name="prefix">What every line of the output begins with.</param>
    internal DraftsInTheirWindow(LiveDraftsFixture fixture, ITestOutputHelper output, string test, string prefix)
    {
        _fixture = fixture;
        _output = output;
        _test = test;
        _prefix = prefix;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    /// <summary>
    /// Makes a draft, has <paramref name="work"/> done on it and takes it away again. One can stand inside another; the
    /// outermost one sweeps and judges.
    /// </summary>
    internal void With(Func<DraftOutcome> make, Action<DraftOutcome> work)
    {
        DraftOutcome? draft = null;
        bool outermost = _depth++ == 0;
        try
        {
            draft = make();
            work(draft);
        }
        finally
        {
            _depth--;
            if (draft != null)
            {
                LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
            }

            if (outermost)
            {
                LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            }
        }

        if (outermost)
        {
            Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
            Assert.True(_wrong.Count == 0, "not as it should be:\n" + string.Join("\n", _wrong));
        }
    }

    /// <summary>Does something in the document of the draft's open window.</summary>
    internal void In(DraftOutcome draft, Action<object> work, bool saveAndClose = false)
    {
        Assert.True(
            LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, document =>
            {
                try
                {
                    work(document);
                }
                catch (Exception ex) when (ex is COMException or RuntimeBinderException or ArgumentException or InvalidCastException)
                {
                    Wrong("Outlook refused a step: 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message.Trim()
                        + " at " + (ex.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains(_test, StringComparison.Ordinal))?.Trim() ?? "?"));
                }
            }, saveAndClose),
            "no open window shows the draft");
    }

    internal void Check(bool right, string what)
    {
        if (!right)
        {
            Wrong(what);
        }
    }

    internal void Wrong(string what)
    {
        _wrong.Add(what);
        Say("WRONG: " + what);
    }

    internal void Say(string line) => _output.WriteLine(_prefix + " " + line);
}
