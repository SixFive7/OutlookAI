// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Xml.Linq;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The add-in's reference to OutlookAI.Core: a ProjectReference to Core's net48 build, which is copied beside the add-in;
/// Core in the solution, so that F5 in Visual Studio builds it; and two global properties of the scripted builds that must
/// not reach Core's build.
/// <para>
/// It reads the repository's own project files, because only Visual Studio's MSBuild can build the add-in. What the add-in
/// may use of Core is held by check 15 of <c>Tools/Checks/check-pinned-constants.ps1</c>.
/// </para>
/// </summary>
public sealed class AddInCoreReferenceTests
{
    private const string CoreProject = @"McpServer\OutlookAI.Core\OutlookAI.Core.csproj";

    [Fact]
    public void TheSolution_HoldsTheAddInAndCore()
    {
        XDocument solution = XDocument.Load(Path.Combine(RepoPaths.RepoRoot(), "OutlookAI.slnx"));

        Assert.Equal(
            new[] { "OutlookAI.csproj", "McpServer/OutlookAI.Core/OutlookAI.Core.csproj" },
            solution.Descendants("Project").Select(p => (string?)p.Attribute("Path")));
    }

    [Fact]
    public void TheAddIn_ReferencesCoresNet48Build_AndCopiesIt()
    {
        XElement reference = Assert.Single(AddInProjectReferences());

        Assert.Equal(CoreProject, (string?)reference.Attribute("Include"));
        Assert.Equal("TargetFramework=net48", Metadata(reference, "SetTargetFramework"));
        Assert.False(string.Equals(Metadata(reference, "ReferenceOutputAssembly"), "false", StringComparison.OrdinalIgnoreCase), "the add-in must compile against Core");
        Assert.False(string.Equals(Metadata(reference, "Private"), "false", StringComparison.OrdinalIgnoreCase), "Core's assemblies must be copied beside OutlookAI.dll");

        XDocument core = XDocument.Load(Path.Combine(RepoPaths.RepoRoot(), CoreProject));
        string frameworks = core.Descendants("TargetFrameworks").Single().Value;
        Assert.Contains("net48", frameworks.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>
    /// Testbed/host/Publish-AddInPayload.ps1 and Tools/Switch-AddInBuild.ps1 pass the add-in's settings as global properties,
    /// and a global property flows into every referenced project unless the reference removes it. PrepareForRunDependsOn,
    /// which keeps a build from registering the add-in with the Outlook of this PC, names VisualStudioForApplicationsBuild, a
    /// target that Core does not have (MSB4057). DefineConstants would replace Core's own symbols, NETFRAMEWORK among them.
    /// </summary>
    [Theory]
    [InlineData("PrepareForRunDependsOn")]
    [InlineData("DefineConstants")]
    public void AGlobalPropertyOfTheScriptedBuilds_DoesNotReachCore(string property)
    {
        XElement reference = Assert.Single(AddInProjectReferences());
        string[] removed = (Metadata(reference, "GlobalPropertiesToRemove") ?? "")
            .Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains(property, removed);
    }

    private static IEnumerable<XElement> AddInProjectReferences()
    {
        XDocument addIn = XDocument.Load(Path.Combine(RepoPaths.RepoRoot(), "OutlookAI.csproj"));
        return addIn.Descendants(addIn.Root!.Name.Namespace + "ProjectReference");
    }

    private static string? Metadata(XElement item, string name) =>
        (string?)item.Element(item.Name.Namespace + name) ?? (string?)item.Attribute(name);
}
