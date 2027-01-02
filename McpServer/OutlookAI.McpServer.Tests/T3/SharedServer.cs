// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using Xunit;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// One server for every test that reads the list of tools, or sends a call that is refused before Outlook is asked. Neither
/// changes the server, so a server for each of them would only cost its start. A test about the start, the end, a time limit or
/// the first drafting call has a server of its own.
/// <para>
/// No test here gets a hit, so an id such as <c>h424242</c> stays one that the server does not know.
/// </para>
/// </summary>
public sealed class SharedServer : IAsyncLifetime
{
    /// <summary>The collection of the tests that share it.</summary>
    public const string Collection = "TestsOverTheWireThatShareAServer";

    /// <summary>The server, which has already handed over the user's writing rules, so that it judges a drafting call.</summary>
    public McpStdioClient Client { get; private set; } = null!;

    /// <summary>The answer to <c>tools/list</c>.</summary>
    public JsonElement ToolList { get; private set; }

    /// <summary>Every tool, as an AI app gets it.</summary>
    public IReadOnlyList<JsonElement> Tools => [.. ToolList.GetProperty("result").GetProperty("tools").EnumerateArray()];

    /// <summary>One tool, as an AI app gets it.</summary>
    public JsonElement Tool(string name) => Tools.Single(tool => tool.GetProperty("name").GetString() == name);

    public async Task InitializeAsync()
    {
        // For all of these tests together, and each of their calls is answered at once.
        Client = await McpStdioClient.StartAndInitializeAsync(timeout: TimeSpan.FromMinutes(5));
        await Client.PrimeWritingRulesGateAsync();
        ToolList = await Client.RoundTripAsync("tools/list", new { });
    }

    public async Task DisposeAsync()
    {
        if (Client != null)
        {
            await Client.DisposeAsync();
        }
    }
}

/// <summary>Gives the tests of the collection their <see cref="SharedServer"/>.</summary>
[CollectionDefinition(SharedServer.Collection)]
public sealed class SharedServerCollection : ICollectionFixture<SharedServer>
{
}
