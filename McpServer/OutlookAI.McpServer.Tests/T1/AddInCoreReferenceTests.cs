// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Xml.Linq;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The library that also runs inside Outlook, OutlookAI.Core.AddIn: the add-in refers to its net48 build, which is copied beside
/// it; it is in the solution, so that F5 in Visual Studio builds it; the two global properties the scripted builds pass do not
/// reach it; and it makes no call that could hang Outlook.
/// <para>
/// The project files are read, because the add-in is MSBuild-only and nothing in this suite can build it.
/// </para>
/// </summary>
public sealed class AddInCoreReferenceTests
{
    private const string Library = @"McpServer\OutlookAI.Core.AddIn\OutlookAI.Core.AddIn.csproj";

    /// <summary>The calls, and the names handed to them, that attach to Outlook, start a COM apartment thread, register a message filter, open a MAPI session or open the search index.</summary>
    private static readonly string[] CouldHangOutlook =
    {
        "CoInitialize", "CoRegisterMessageFilter", "CollatorDSO", "GetActiveObject", "GetTypeFromCLSID", "GetTypeFromProgID",
        "MAPIInitialize", "MAPILogon", "OleDb", "Outlook.Application", "SetApartmentState", "SystemIndex",
    };

    [Fact]
    public void TheSolution_HoldsTheAddInAndItsLibrary()
    {
        Assert.Equal(new[] { "OutlookAI.csproj", Library.Replace('\\', '/') }, Load("OutlookAI.slnx").Descendants("Project").Select(p => (string?)p.Attribute("Path")));
    }

    [Fact]
    public void TheAddIn_RefersToTheLibrarysNet48Build_AndCopiesIt()
    {
        XElement reference = Assert.Single(AddInProjectReferences());

        Assert.Equal(Library, (string?)reference.Attribute("Include"));
        Assert.Equal("TargetFramework=net48", Metadata(reference, "SetTargetFramework"));
        // The add-in compiles against it and needs its .dll beside it at run time.
        Assert.False(string.Equals(Metadata(reference, "ReferenceOutputAssembly"), "false", StringComparison.OrdinalIgnoreCase), "the add-in must compile against its library");
        Assert.False(string.Equals(Metadata(reference, "Private"), "false", StringComparison.OrdinalIgnoreCase), "the library must be copied beside OutlookAI.dll");

        string frameworks = Load(Library).Descendants("TargetFrameworks").Single().Value;
        Assert.Contains("net48", frameworks.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>
    /// A hang or a crash in what these calls do takes Outlook down with it. The library refers to no other project, so it cannot
    /// name the classes of OutlookAI.Core that do them; this holds that it does none of them itself.
    /// </summary>
    [Fact]
    public void TheAddInsLibrary_MakesNoCallThatCouldHangOutlook()
    {
        Assert.Empty(Load(Library).Descendants("ProjectReference"));
        Assert.Empty(CallsThatCouldHangOutlook(typeof(ComposeDocument).Assembly));

        // OutlookAI.Core makes nine of them, so the search sees them where they are.
        Assert.Equal(
            CouldHangOutlook.Except(new[] { "CoInitialize", "GetActiveObject", "GetTypeFromCLSID" }),
            CallsThatCouldHangOutlook(typeof(OutlookComSession).Assembly).Order(StringComparer.Ordinal));
    }

    /// <summary>
    /// Testbed/host/Publish-AddInPayload.ps1 and Tools/Switch-AddInBuild.ps1 pass the add-in's settings
    /// as GLOBAL properties, and a global property flows into every referenced project unless the
    /// reference removes it. PrepareForRunDependsOn, which keeps those builds from registering the add-in, names
    /// VisualStudioForApplicationsBuild, which the library does not have (MSB4057); DefineConstants
    /// (VSTO40;TRACE) would replace the library's own symbols, NETFRAMEWORK among them.
    /// </summary>
    [Theory]
    [InlineData("PrepareForRunDependsOn")]
    [InlineData("DefineConstants")]
    public void AGlobalPropertyOfTheScriptedBuilds_DoesNotReachTheLibrary(string property)
    {
        XElement reference = Assert.Single(AddInProjectReferences());
        string[] removed = (Metadata(reference, "GlobalPropertiesToRemove") ?? "")
            .Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains(property, removed);
    }

    private static IEnumerable<string> CallsThatCouldHangOutlook(Assembly library)
    {
        string[] named = library.GetTypes().SelectMany(IlReader.BodiesOf).SelectMany(IlReader.Read)
            .Select(i => i.Text ?? i.Method?.DeclaringType?.FullName + "." + i.Method?.Name).Distinct().ToArray();
        return CouldHangOutlook.Where(call => named.Any(n => n.Contains(call, StringComparison.OrdinalIgnoreCase)));
    }

    private static XDocument Load(string project) => XDocument.Load(Path.Combine(RepoPaths.RepoRoot(), project));

    private static IEnumerable<XElement> AddInProjectReferences()
    {
        XDocument addIn = Load("OutlookAI.csproj");
        return addIn.Descendants(addIn.Root!.Name.Namespace + "ProjectReference");
    }

    private static string? Metadata(XElement item, string name) =>
        (string?)item.Element(item.Name.Namespace + name) ?? (string?)item.Attribute(name);
}
