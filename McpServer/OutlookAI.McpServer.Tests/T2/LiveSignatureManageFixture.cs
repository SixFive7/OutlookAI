// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the tests of manage_signature share: the MailService under test, a marker for the names of this run's test
/// signatures, and a record of the person's signature files and signature settings, taken before any test runs. Without
/// that record no test of the collection runs. At the end the fixture removes what test signatures are left and fails
/// when any other signature file or any signature setting is not as it was.
/// </summary>
public sealed class LiveSignatureManageFixture : IDisposable
{
    public LiveSignatureManageFixture()
    {
        Settings = LiveTestSettings.Load();

        // Without a count of every store no live test runs. Only the first fixture of the process counts.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
        RunMarker = LiveRunMarker.ForFixture("sig");

        // Without this record no test of the collection runs.
        Snapshot = SignatureDirectorySnapshot.Capture();
        RegistrySnapshot = SignatureRegistrySnapshot.Capture();
    }

    public SignatureRegistrySnapshot RegistrySnapshot { get; }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    public string RunMarker { get; }

    /// <summary>The signature files before the tests, by their hashes.</summary>
    public SignatureDirectorySnapshot Snapshot { get; }

    /// <summary>A test signature name of this run: OutlookAI-McpTest-Mgr, the marker and the label.</summary>
    public string TestSignatureName(string label)
    {
        return SignatureCatalog.TestSignaturePrefix + "Mgr" + RunMarker + label;
    }

    public void Dispose()
    {
        try
        {
            DisposeCore();
        }
        finally
        {
            // Outside the clean-up, so that an error there cannot keep the tripwire from counting.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.SignatureManage);
        }
    }

    private void DisposeCore()
    {
        try
        {
            // Each test cleans up after itself; this takes what a broken-off one left. Only names that begin with the
            // test prefix go, so it never touches one of the person's signatures.
            string directory = SignatureCatalog.DefaultSignatureDirectory;
            if (Directory.Exists(directory))
            {
                foreach (string entry in Directory.GetFileSystemEntries(directory))
                {
                    string name = Path.GetFileName(entry);
                    if (!name.StartsWith(SignatureCatalog.TestSignaturePrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (Directory.Exists(entry))
                    {
                        Directory.Delete(entry, recursive: true);
                    }
                    else
                    {
                        File.Delete(entry);
                    }
                }
            }
        }
        catch (Exception)
        {
            // A test signature that cannot be removed does not hide the check below, which decides about the person's own.
        }
        finally
        {
            Service.Dispose();
        }

        // The person's signature files must be the same byte for byte, and every signature setting as it was.
        try
        {
            Snapshot.VerifyRealSignaturesUntouched();
        }
        finally
        {
            RegistrySnapshot.VerifySettingsUntouched();
        }
    }
}

[CollectionDefinition(LiveCollections.SignatureManage)]
public sealed class LiveSignatureManageCollection : ICollectionFixture<LiveSignatureManageFixture>
{
}
