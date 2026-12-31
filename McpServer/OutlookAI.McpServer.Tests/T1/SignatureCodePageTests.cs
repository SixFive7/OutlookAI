// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Reflection;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// .NET knows the Windows code pages only once somebody has registered them, and
/// <see cref="SignatureText"/> does. Until 2026-12-28 the code that writes a signature's RTF version
/// asked .NET itself for code page 1252, before anything had: a mail server whose first signature work
/// was a create from plain text answered "No data is available for encoding 1252" - 60 fresh servers
/// of 60 on Office LTSC 2021 (run 20261228-131439-unindexed-3cf0a66b7a67). On Office LTSC 2024 it did
/// not show, because there a create first reads the signatures that exist, which registers them.
/// <para>
/// No test in the test host can see that fault by calling the code: another test there has registered
/// the code pages, for the whole process. So one test here makes its signature in a process of its own,
/// and the other holds Core and the server to the one way in.
/// </para>
/// </summary>
public sealed class SignatureCodePageTests
{
    [Theory]
    [InlineData("text", "Jan Modaal, Café €")]
    [InlineData("html", "<p>Jan Modaal, Café €</p>")]
    [InlineData("rtf", @"{\rtf1\ansi\ansicpg1252 Jan Modaal, Caf\'e9 \'80}")]
    public void ACreateThatIsTheFirstThingItsProcessDoes_WritesTheSignature(string format, string body)
    {
        string dir = Path.Combine(Path.GetTempPath(), "OutlookAI-FreshSignature-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            using Process process = StressProgram.Start(StressProgram.Net11, "signature", StressProgram.Quote(dir), format, StressProgram.Quote(body));
            string said = process.StandardOutput.ReadToEnd();
            Assert.True(process.WaitForExit(60_000), "the process did not end; it said: " + said);

            Assert.True(process.ExitCode == 0, "a create from " + format + " in a fresh process: " + said);
            Assert.Contains(@"Caf\'e9 \'80", File.ReadAllText(Path.Combine(dir, "Fresh.rtf")), StringComparison.Ordinal);
            Assert.Contains("Café €", File.ReadAllText(Path.Combine(dir, "Fresh.txt")), StringComparison.Ordinal);
            Assert.True(File.Exists(Path.Combine(dir, "Fresh.htm")), "the HTML version is missing");
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void CoreAndTheServer_AskForACodePageOnlyThroughSignatureText()
    {
        // The reader sees a direct request, by call and by method group, and sees SignatureText's own.
        Assert.Equal(2, DirectRequests(new[] { typeof(AsksDirectly) }).Count);
        Assert.NotEmpty(DirectRequests(IlReader.WithNestedTypes(typeof(SignatureText))));

        HashSet<Type> theOneWayIn = IlReader.WithNestedTypes(typeof(SignatureText)).ToHashSet();
        List<string> elsewhere = DirectRequests(
            new[] { typeof(SignatureText).Assembly, typeof(OutlookTools).Assembly }
                .SelectMany(a => a.GetTypes())
                .Where(t => !theOneWayIn.Contains(t)));

        Assert.True(elsewhere.Count == 0,
            "Ask SignatureText.CodePage or StrictCodePage instead - .NET refuses a Windows code page until SignatureText has "
            + "registered them, and this may be the first request in its process:" + Environment.NewLine
            + string.Join(Environment.NewLine, elsewhere));
    }

    /// <summary>The methods of these types that name <see cref="Encoding"/>'s own lookup or its registration.</summary>
    private static List<string> DirectRequests(IEnumerable<Type> types)
    {
        return types
            .SelectMany(IlReader.BodiesOf)
            .Where(body => IlReader.Read(body).Any(i => i.Method is MethodBase named
                && named.DeclaringType == typeof(Encoding)
                && named.Name is nameof(Encoding.GetEncoding) or nameof(Encoding.RegisterProvider)))
            .Select(body => body.DeclaringType!.FullName + "." + body.Name)
            .ToList();
    }

    /// <summary>What the check above has to see. Never run.</summary>
    private static class AsksDirectly
    {
        internal static Encoding ByCall() => Encoding.GetEncoding(1252);

        internal static Func<int, Encoding> ByMethodGroup() => Encoding.GetEncoding;
    }
}
