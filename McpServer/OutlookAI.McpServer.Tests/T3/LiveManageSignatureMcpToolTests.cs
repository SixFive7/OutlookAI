// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.Core.AddIn;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// manage_signature over the wire, on the real Signatures folder: one signature with the tests' prefix is made, changed and
/// deleted. It checks the fields of the answers, the backups, that a default for a profile that does not exist is refused before
/// anything is written, and the audit lines. The collection's fixture shows afterwards that the person's own signatures are the
/// same byte for byte.
/// </summary>
[Collection(LiveCollections.SignatureManage)]
[Trait("Category", "Live")]
public sealed class LiveManageSignatureMcpToolTests
{
    private readonly LiveSignatureManageFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveManageSignatureMcpToolTests(LiveSignatureManageFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "LocalSignatures")]
    public async Task ManageSignature_FullCycle_OverRealStdio_WithBackupPathsAndAudit()
    {
        string name = _fixture.TestSignatureName("Wire");
        string directory = SignatureCatalog.DefaultSignatureDirectory;
        // The server's own process writes the real log, and AuditIsolation reaches the test's process alone.
        int auditBefore = AuditLines.Count(AuditLog.DefaultLogPath);
        List<string> backupsToCleanUp = new();

        try
        {
            await using McpStdioClient client = await McpStdioClient.StartAndInitializeAsync(TimeSpan.FromMinutes(5));

            // Create.
            JsonElement created = await client.CallToolAsync("manage_signature", new
            {
                action = "create",
                name,
                body_text = "Wire lifecycle " + _fixture.RunMarker,
            });
            Assert.Equal("create", Field(created, "action").GetString());
            Assert.Equal(name, Field(created, "name").GetString());
            Assert.Equal(3, Field(created, "filesWritten").GetArrayLength());
            Assert.False(created.TryGetProperty("backupPath", out _), "create must not report a backup");
            Assert.True(File.Exists(Path.Combine(directory, name + ".htm")));

            // list_signatures gives it.
            JsonElement listed = await client.CallToolAsync("list_signatures", new { });
            Assert.Contains(Field(listed, "signatures").EnumerateArray(),
                s => s.GetProperty("name").GetString() == name);

            // An update keeps a backup. It has to bring every form that the signature has, and create wrote all three.
            JsonElement updated = await client.CallToolAsync("manage_signature", new
            {
                action = "update",
                name,
                body_html = "<p>Wire updated " + _fixture.RunMarker + "</p>",
                body_rtf = @"{\rtf1\ansi Wire updated " + _fixture.RunMarker + "}",
                body_text = "Wire updated " + _fixture.RunMarker,
            });
            string? updateBackup = Field(updated, "backupPath").GetString();
            Assert.NotNull(updateBackup);
            backupsToCleanUp.Add(updateBackup!);
            Assert.StartsWith(SignatureManager.DefaultBackupRoot, updateBackup!, StringComparison.OrdinalIgnoreCase);
            Assert.True(Directory.Exists(updateBackup!), "the update backup directory must exist");

            // A default for a profile that does not exist is refused, and the files stay as they are.
            JsonElement rejected = await client.CallToolAsync("manage_signature", new
            {
                action = "update",
                name,
                body_text = "should not land",
                default_for = new { profile = "OutlookAI-NoSuchProfile-" + _fixture.RunMarker, account = "stranger@nowhere.test", scope = "new" },
            });
            Assert.Equal("InvalidArgument", Field(rejected, "error").GetProperty("type").GetString());
            Assert.Contains("does not exist", Field(rejected, "error").GetProperty("message").GetString(),
                StringComparison.OrdinalIgnoreCase);
            string kept = File.ReadAllText(Path.Combine(directory, name + ".txt"));
            Assert.Contains("Wire updated " + _fixture.RunMarker, kept, StringComparison.Ordinal);
            Assert.DoesNotContain("should not land", kept, StringComparison.Ordinal);

            // Delete: another backup, and the files are gone.
            JsonElement deleted = await client.CallToolAsync("manage_signature", new { action = "delete", name });
            string? deleteBackup = Field(deleted, "backupPath").GetString();
            Assert.NotNull(deleteBackup);
            backupsToCleanUp.Add(deleteBackup!);
            Assert.True(Field(deleted, "filesDeleted").GetArrayLength() >= 3);
            Assert.False(File.Exists(Path.Combine(directory, name + ".htm")));

            // The audit lines of the server's own process.
            IReadOnlyList<string> lines = AuditLines.After(AuditLog.DefaultLogPath, auditBefore);
            Assert.Contains(lines, l => l.Contains(" op=manage_signature ", StringComparison.Ordinal)
                && l.Contains("action=\"create\"", StringComparison.Ordinal)
                && l.Contains("name=\"" + name + "\"", StringComparison.Ordinal));
            Assert.Contains(lines, l => l.Contains(" op=manage_signature ", StringComparison.Ordinal)
                && l.Contains("action=\"delete\"", StringComparison.Ordinal)
                && l.Contains("name=\"" + name + "\"", StringComparison.Ordinal));
            _output.WriteLine("wire cycle ok: shapes + 2 backups + audit lines from the server process");
        }
        finally
        {
            foreach (string extension in new[] { ".htm", ".html", ".rtf", ".txt" })
            {
                string path = Path.Combine(directory, name + extension);
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }

            string resources = Path.Combine(directory, name + "_files");
            if (Directory.Exists(resources))
            {
                Directory.Delete(resources, recursive: true);
            }

            foreach (string backup in backupsToCleanUp)
            {
                try
                {
                    if (Directory.Exists(backup))
                    {
                        Directory.Delete(backup, recursive: true);
                    }
                }
                catch (IOException)
                {
                }
            }
        }

        Assert.Empty(Directory.GetFileSystemEntries(directory, SignatureCatalog.TestSignaturePrefix + "*Wire*"));
    }

    /// <summary>A field of a tool's answer, or a failure that shows what the tool answered instead.</summary>
    private static JsonElement Field(JsonElement answer, string name)
    {
        Assert.True(answer.TryGetProperty(name, out JsonElement value), "the tool answered without '" + name + "': " + answer.GetRawText());
        return value;
    }
}
