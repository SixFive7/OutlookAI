// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The two walks over the folders of the check of new mail pass a refused sort to the counter as it is. Passed on the
/// other way round, a healthy mailbox would report a refusal for every folder, and a mailbox where the sort fails would
/// report none.
/// <para>
/// The walks need the folders of a running Outlook, so the compiled method is read instead. That shows only that the
/// value is not turned round on its way to the counter; that the value is right, and that the counter counts, is held
/// by <see cref="SweepRefusalTelemetryTests"/>. One test gives the reader a method that does turn it round, so that a
/// reader that sees nothing fails.
/// </para>
/// </summary>
public sealed class SweepSortWiringTests
{
    /// <summary>
    /// The two walks. They stand here by name, so that one which stops counting fails too.
    /// </summary>
    private static readonly string[] SweepWalks = { "SweepFoldersNewerThan", "SweepScopedFolderById" };

    // ------------------------------------------------------------- the sort-refusal join

    [Fact]
    public void BothSweepWalksStillFeedTheRefusalCounter()
    {
        foreach (string walk in SweepWalks)
        {
            Assert.Single(CallsTo(Walk(walk), nameof(OutlookComSession.AddSortRefusal)));
        }
    }

    [Fact]
    public void NeitherSweepWalkNegatesTheFlagOnItsWayToTheCounter()
    {
        // sweep.sortRefusedFolders is the only sign of a sort that fails.
        foreach (string walk in SweepWalks)
        {
            Assert.All(
                CallsTo(Walk(walk), nameof(OutlookComSession.AddSortRefusal)),
                call => Assert.False(
                    NegatedImmediatelyBefore(call.Method, call.Offset),
                    walk + " negates the sort-refusal flag before counting it."));
        }
    }

    [Fact]
    public void TheDetectorStillRecognisesTheExactMutationItExistsFor()
    {
        // Another compiler could write the same thing in other instructions, and the test above would then pass without
        // seeing anything.
        MethodInfo negated = typeof(SweepSortWiringTests).GetMethod(
            nameof(MutatedShape_CountsTheFlagNEGATED), BindingFlags.NonPublic | BindingFlags.Static)!;
        MethodInfo plain = typeof(SweepSortWiringTests).GetMethod(
            nameof(ShippedShape_CountsTheFlagAsItIs), BindingFlags.NonPublic | BindingFlags.Static)!;

        (MethodBase _, int negatedOffset) = Assert.Single(
            CallsTo(new[] { negated }, nameof(OutlookComSession.AddSortRefusal)));
        Assert.True(
            NegatedImmediatelyBefore(negated, negatedOffset),
            "the detector no longer recognises a negated flag, so the two assertions above prove nothing.");

        (MethodBase _, int plainOffset) = Assert.Single(
            CallsTo(new[] { plain }, nameof(OutlookComSession.AddSortRefusal)));
        Assert.False(
            NegatedImmediatelyBefore(plain, plainOffset),
            "the detector fires on the SHIPPED shape, so it would fail whatever the walks did.");
    }

    /// <summary>As both walks have it. Compiled, never called.</summary>
    private static int ShippedShape_CountsTheFlagAsItIs(int refusedSoFar, bool sortRefused)
    {
        return OutlookComSession.AddSortRefusal(refusedSoFar, sortRefused);
    }

    /// <summary>The same turned round. Compiled, never called.</summary>
    private static int MutatedShape_CountsTheFlagNEGATED(int refusedSoFar, bool sortRefused)
    {
        return OutlookComSession.AddSortRefusal(refusedSoFar, !sortRefused);
    }

    // ------------------------------------------------------------- the IL reader

    /// <summary>
    /// The compiled bodies of the walk <paramref name="name"/>. It does its work in a lambda on Outlook's thread, so the method
    /// itself has no call to the counter.
    /// </summary>
    private static IReadOnlyList<MethodBase> Walk(string name)
    {
        MethodInfo walk = typeof(OutlookComSession).GetMethod(
            name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static)
            ?? throw new InvalidOperationException(
                "OutlookComSession." + name + " is gone or renamed, and this pin no longer reaches it.");
        return IlReader.BodiesOf(walk).ToList();
    }

    /// <summary>
    /// Every call in <paramref name="bodies"/> to <paramref name="callee"/> of <see cref="OutlookComSession"/>, with its place.
    /// </summary>
    private static List<(MethodBase Method, int Offset)> CallsTo(IReadOnlyList<MethodBase> bodies, string callee)
    {
        return bodies.SelectMany(body => IlReader.Read(body)
                .Where(i => i.Method?.DeclaringType == typeof(OutlookComSession) && i.Method.Name == callee)
                .Select(i => (body, i.Offset)))
            .ToList();
    }

    /// <summary>
    /// Whether the three bytes before the call are <c>ldc.i4.0; ceq</c>, which is how C# compiles <c>!flag</c> right
    /// before a call. A value turned round further up, or in another method, is not seen.
    /// </summary>
    private static bool NegatedImmediatelyBefore(MethodBase method, int callOffset)
    {
        byte[] il = IlReader.SafeIl(method)!;
        return callOffset >= 3
            && il[callOffset - 3] == 0x16
            && il[callOffset - 2] == 0xFE
            && il[callOffset - 1] == 0x01;
    }
}
