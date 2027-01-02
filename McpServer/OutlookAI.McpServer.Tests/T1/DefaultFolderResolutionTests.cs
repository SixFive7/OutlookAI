// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How the check for new mail tells "this store has no Junk Email folder" from "this folder is there and will not open"
/// (<see cref="OutlookComSession.ClassifyDefaultFolder"/>). If the two were one, every search in a profile with a store without
/// such a folder would call itself incomplete. Whether a search may answer is decided by the numbers of mails (<see cref="SearchAnswerOrRefusalTests"/>).
/// <para>
/// The answers of Outlook are made up here. They rest on what Microsoft documents for <c>Store.GetDefaultFolder</c>: null when
/// the store has no such folder. <c>T2/LiveSweepScopeTests</c> sees it with a real Outlook.
/// </para>
/// <para>
/// In a data file that call can make the folder it is asked for, so <see cref="SpecialFolders.Resolve"/> first finds out
/// whether the folder is there (<see cref="ReadOnlyFolderLookupTests"/>).
/// </para>
/// </summary>
public sealed class DefaultFolderResolutionTests
{
    /// <summary>MAPI_E_NOT_FOUND, the code that most looks like "no such folder".</summary>
    private const int MapiNotFound = unchecked((int)0x8004010F);

    /// <summary>RPC_S_SERVER_UNAVAILABLE: Outlook went away during the call.</summary>
    private const int RpcServerUnavailable = unchecked((int)0x800706BA);

    [Fact]
    public void ResolvedFolder_IsSwept()
    {
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Resolved,
            OutlookComSession.ClassifyDefaultFolder(new object(), failure: null));
    }

    [Fact]
    public void NullAnswer_IsAbsence_BecauseThatIsWhatTheApiReturnsForAFolderTheStoreDoesNotHave()
    {
        // The return value says it. Nothing is thrown, so no error can tell this case.
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Absent,
            OutlookComSession.ClassifyDefaultFolder(folder: null, failure: null));
    }

    [Fact]
    public void EveryComCallFailure_IsUnreadable_NotAbsence()
    {
        // The kinds of exception the resolver catches (OutlookComSession.IsComCallFailure). Any other ends the whole check.
        List<Exception> failures = new List<Exception>
        {
            new COMException("folder will not open", RpcServerUnavailable),
            new COMException("operation failed", unchecked((int)0x80004005)),
            new ArgumentException("late-bound E_INVALIDARG"),
            new InvalidCastException("late-bound type mismatch"),
            new MissingMemberException("Could not get dispatch ID for GetDefaultFolder"),
            new InvalidComObjectException("detached RCW"),
            new Microsoft.CSharp.RuntimeBinder.RuntimeBinderException(
                "Cannot perform runtime binding on a null reference"),
        };

        foreach (Exception failure in failures)
        {
            Assert.Equal(
                OutlookComSession.DefaultFolderResolution.Unreadable,
                OutlookComSession.ClassifyDefaultFolder(folder: null, failure));
        }
    }

    [Fact]
    public void AFailureThatLooksLikeNotFound_IsStillUnreadable()
    {
        // Counted as absent, a folder whose mail is missing from the answer would go unmentioned. An absent folder counted as
        // a failure would only report too much.
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Unreadable,
            OutlookComSession.ClassifyDefaultFolder(folder: null, new COMException("not found", MapiNotFound)));
    }

    [Fact]
    public void AFailureWins_EvenIfSomethingCameBackWithIt()
    {
        Assert.Equal(
            OutlookComSession.DefaultFolderResolution.Unreadable,
            OutlookComSession.ClassifyDefaultFolder(new object(), new COMException("half-open", RpcServerUnavailable)));
    }

    [Fact]
    public void AnAbsentFolder_IsCarriedOutOfTheComLayerApartFromSkippedFolders()
    {
        ComSweepResult result = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 3,
            foldersSkipped: 0,
            sweptFolders: new[] { "alice@example.com/Inbox", "alice@example.com/Sent Items", "alice@example.com/Deleted Items" },
            foldersAbsent: 1);

        Assert.Equal(0, result.FoldersSkipped);
        Assert.Equal(0, result.FoldersFailed);
        Assert.Equal(1, result.FoldersAbsent);

        // A search of one folder asks for that folder by its id. When it does not open it is skipped, never absent.
        ComSweepResult scoped = new ComSweepResult(Array.Empty<ComMailBrief>(), foldersSwept: 1, foldersSkipped: 0);
        Assert.Equal(0, scoped.FoldersAbsent);
    }
}
