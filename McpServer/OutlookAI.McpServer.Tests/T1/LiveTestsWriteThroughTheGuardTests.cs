// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// No live test reaches the product past the guard of the Exchange VM's test account: what it writes goes through
/// <see cref="LiveMailServices"/>, through the tests' own mailer, or through the server and its gate. Read from the compiled code.
/// </summary>
public sealed class LiveTestsWriteThroughTheGuardTests
{
    /// <summary>The members of a session that the guard checks first, read from the guard itself.</summary>
    private static readonly HashSet<string> Checked = IlReader.BodiesOf(typeof(LiveGuardedOutlookSession))
        .Where(body => body.IsPublic && IlReader.CalleesOf(body).Any(c => c.Name.StartsWith("Refuse", StringComparison.Ordinal)))
        .Select(body => body.Name)
        .ToHashSet(StringComparer.Ordinal);

    /// <summary>Why <paramref name="body"/> goes past the guard, or null.</summary>
    private static string? PastTheGuard(MethodBase body)
    {
        List<MethodBase> callees = IlReader.Read(body).Where(i => i.Method != null).Select(i => i.Method!).ToList();
        bool makesAService = callees.Any(c => c.DeclaringType == typeof(MailService) && c.IsConstructor);
        if (makesAService && !callees.Any(c => c.IsConstructor && c.DeclaringType!.Assembly == body.Module.Assembly && typeof(IComGateway).IsAssignableFrom(c.DeclaringType)))
        {
            return "makes a MailService of its own, and LiveMailServices.CreateDefault makes the guarded one";
        }

        MethodBase? write = callees.FirstOrDefault(c => Checked.Contains(c.Name) && typeof(IOutlookSession).IsAssignableFrom(c.DeclaringType));
        return write == null || callees.Any(c => c.DeclaringType == typeof(LiveMailServices) && c.Name == nameof(LiveMailServices.Guarded))
            ? null
            : "calls " + write.Name + " on a session of its own, and LiveMailServices.Guarded puts the guard before one";
    }

    [Fact]
    public void NoLiveTestMakesItsOwnService_OrWritesThroughAnUnguardedSession()
    {
        Type[] theGuard = { typeof(LiveGuardedOutlookSession), typeof(LiveMailServices) };
        List<string> problems = new();
        int bodies = 0;
        foreach (Type type in typeof(LiveMailServices).Assembly.GetTypes().Where(t => !t.IsNested && !theGuard.Contains(t)))
        {
            // A class of T3 whose tests are not live talks to stand-ins and to no Outlook.
            bool live = Traits.IsLiveClass(type);
            bool holdsTests = type.GetMethods().Any(m => m.GetCustomAttributes(typeof(FactAttribute), inherit: true).Length > 0);
            if (type.Namespace is not ("OutlookAI.McpServer.Tests.T2" or "OutlookAI.McpServer.Tests.T3") || (holdsTests && !live))
            {
                continue;
            }

            foreach (MethodBase body in IlReader.WithNestedTypes(type).SelectMany(IlReader.BodiesOf))
            {
                bodies++;
                if (PastTheGuard(body) is { } why)
                {
                    problems.Add(type.Name + ", in " + body.DeclaringType!.Name + "." + body.Name + ": " + why + ".");
                }
            }
        }

        Assert.Empty(problems);
        Assert.InRange(bodies, 2000, int.MaxValue);
    }

    [Fact]
    public void TheCheck_SeesBothWays_AndLetsTheGuardedOnesThrough()
    {
        Assert.Contains(nameof(IOutlookSession.TryMoveItemToFolder), Checked);
        Assert.Contains(nameof(IOutlookSession.TrySendDraft), Checked);
        Assert.Contains(nameof(IOutlookSession.TryCreateContact), Checked);
        Assert.DoesNotContain(nameof(IOutlookSession.TryReadItem), Checked);

        // The constructor is the only way to a service, so that it is the only one to look for.
        Assert.DoesNotContain(
            typeof(MailService).GetMethods(BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic), m => m.ReturnType == typeof(MailService));

        string? Of(string control) => PastTheGuard(typeof(LiveTestsWriteThroughTheGuardTests).GetMethod(control, BindingFlags.Static | BindingFlags.NonPublic)!);
        Assert.Contains("MailService of its own", Of(nameof(MakesAServiceOverTheProductsGateway)), StringComparison.Ordinal);
        Assert.Contains("TryDiscardDraft", Of(nameof(WritesThroughItsOwnSession)), StringComparison.Ordinal);
        Assert.Null(Of(nameof(WritesThroughTheGuard)));
        Assert.Null(Of(nameof(ReadsThroughItsOwnSession)));
    }

    private static MailService MakesAServiceOverTheProductsGateway() => new(new ComGateway());

    private static object? WritesThroughItsOwnSession(OutlookComSession session) => session.TryDiscardDraft("id", null, out _);

    private static object? WritesThroughTheGuard(OutlookComSession session) => LiveMailServices.Guarded(session).TryDiscardDraft("id", null, out _);

    private static object? ReadsThroughItsOwnSession(OutlookComSession session) => session.TryReadItem("id", null, false, false, out _);
}
