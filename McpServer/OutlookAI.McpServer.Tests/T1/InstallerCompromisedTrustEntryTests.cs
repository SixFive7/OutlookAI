// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using System.Text.RegularExpressions;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup removes the entries that make Office trust the leaked signing key, whose certificate signed v1.0.0.1 to v2.3.1.111.
/// Read out of <c>Installer.iss</c>, whose Pascal runs nowhere in this suite.
/// <para>
/// Who clicks Install at Office's question "Publisher cannot be verified" gets an entry under
/// HKCU\Software\Microsoft\VSTO\Security\Inclusion with the add-in's address and the public key that signed it. From then on
/// Office's VSTO runtime loads any add-in at that address signed with that key without asking: it compares the address and
/// the key and never looks at the certificate. So the entry stays dangerous after the certificate is gone, and is found by
/// the key. Setup carries only the key's public half, which names nobody.
/// </para>
/// </summary>
public sealed class InstallerCompromisedTrustEntryTests
{
    /// <summary>
    /// The SHA-256 of the leaked key's modulus, which ties the installer's text to the certificate with the SHA-1 thumbprint
    /// E205060633DD7062D4F90033130542948A69D068. That certificate is not in this repository and must not be
    /// (<see cref="InstallerCompromisedCertificateTests"/>).
    /// </summary>
    private const string ModulusSha256 = "5C1D4C01B1E620EA2A41967C0272868B8EDA368F01E563778E8ABD42C9C724C3";

    /// <summary>Where the VSTO runtime keeps what a person trusts, under HKCU.</summary>
    private const string InclusionKey = @"Software\Microsoft\VSTO\Security\Inclusion";

    [Fact]
    public void TheKeyIsNamedByItsModulusAlone_WrittenOnceInTheInstaller()
    {
        string iss = InstallerScript.Text();
        string modulus = InstallerScript.Define(iss, "CompromisedKeyModulus");
        byte[] bytes = Convert.FromBase64String(modulus);

        Assert.Equal(ModulusSha256, Convert.ToHexString(SHA256.HashData(bytes)));
        // 1024 bits without a leading zero byte, in the base64 that .NET's ToXmlString writes: that is how the VSTO runtime stores
        // the key.
        Assert.Equal(128, bytes.Length);
        Assert.True(bytes[0] >= 0x80, "the modulus starts with a zero byte, which the runtime never writes");
        Assert.Equal(modulus, Convert.ToBase64String(bytes));
        // Written once, so no use of it can have another value.
        Assert.Single(Regex.Matches(iss, Regex.Escape(modulus)));
        Assert.Contains("Pos('{#CompromisedKeyModulus}', WithoutWhiteSpace(PublicKey)) > 0", InstallerScript.Routine(iss, "procedure", "RemoveCompromisedTrustEntries"));
    }

    [Fact]
    public void EveryEntryHoldingTheKeyIsRemoved_MatchedOnThePublicKeyAlone()
    {
        string iss = InstallerScript.Text();
        string remove = InstallerScript.Routine(iss, "procedure", "RemoveCompromisedTrustEntries");

        Assert.Matches(@"(?m)^\s*VstoInclusionKey = '" + Regex.Escape(InclusionKey) + "';\r?$", iss);
        Assert.Contains("RegGetSubkeyNames(HKCU, VstoInclusionKey, Names)", remove);
        Assert.Contains(@"RegQueryStringValue(HKCU, VstoInclusionKey + '\' + Names[I], 'PublicKey', PublicKey)", remove);
        Assert.Contains(@"RegDeleteKeyIncludingSubkeys(HKCU, VstoInclusionKey + '\' + Names[I])", remove);
        // Never the Url: it names a person's folders, and the key alone says whether the entry is for the leaked one.
        Assert.DoesNotContain("Url", remove, StringComparison.Ordinal);
        // One list read, one value read, one key deleted: nothing else in the registry is touched.
        Assert.Equal(new[] { "RegGetSubkeyNames", "RegQueryStringValue", "RegDeleteKeyIncludingSubkeys" },
                     Regex.Matches(remove, @"\b(Reg\w+)\(").Select(m => m.Groups[1].Value).ToArray());
    }

    [Fact]
    public void EveryInstallUpdateAndUninstallRunsIt_BeforeTheCertificateStores()
    {
        string iss = InstallerScript.Text();

        // Outside the block for an install by hand, so a silent update runs it too.
        Assert.Matches(@"InstallCertificate;\s+(?://[^\n]*\n\s*)*RemoveCompromisedTrustEntries;\s+RemoveCompromisedCertificate;", InstallerScript.Routine(iss, "procedure", "CurStepChanged"));
        Assert.Matches(@"if CurUninstallStep = usUninstall then\s+begin(?:\s+(?:\w+;|//[^\n]*))*\s+RemoveCompromisedTrustEntries;\s+RemoveCompromisedCertificate;", InstallerScript.Routine(iss, "procedure", "CurUninstallStepChanged"));
    }

    [Fact]
    public void WhiteSpaceIsWhatTheBase64DecoderSkips_AndNothingElse()
    {
        // .NET's base64 decoder skips space, tab, carriage return and line feed, so a value over several lines is still the key to
        // the runtime.
        Assert.Equal(new[] { '\t', '\n', '\r', ' ' }, DroppedCharacters(InstallerScript.Text()).OrderBy(c => c).ToArray());
    }

    /// <summary>
    /// Setup's rule on the key in each spelling that the VSTO runtime reads as this key. On .NET Framework 4.8, which the runtime
    /// uses, all five are equal to the first. A modulus with a leading zero byte and another exponent are not, so the rule need
    /// not find those.
    /// </summary>
    [Theory]
    [InlineData("canonical")]
    [InlineData("wrapped")]
    [InlineData("namespaced")]
    [InlineData("prefixed")]
    [InlineData("swapped")]
    public void TheRuleFindsTheKeyInEverySpellingTheRuntimeReadsAsIt(string spelling)
    {
        string iss = InstallerScript.Text();

        Assert.True(InstallerRuleMatches(iss, Spell(InstallerScript.Define(iss, "CompromisedKeyModulus"), spelling)));
    }

    [Fact]
    public void TheRuleLeavesEveryOtherKeysEntry()
    {
        string iss = InstallerScript.Text();
        using RSA other = RSA.Create(1024);
        string otherModulus = Convert.ToBase64String(other.ExportParameters(false).Modulus!);

        Assert.False(InstallerRuleMatches(iss, Spell(otherModulus, "canonical")));
        Assert.False(InstallerRuleMatches(iss, string.Empty));
    }

    /// <summary>The characters WithoutWhiteSpace drops, read out of its Pascal: each <c>S[I] &lt;&gt; ...</c>.</summary>
    private static HashSet<char> DroppedCharacters(string iss)
    {
        string function = InstallerScript.Routine(iss, "function", "WithoutWhiteSpace");
        var dropped = new HashSet<char>();
        foreach (Match m in Regex.Matches(function, @"S\[I\] <> (?:'(.)'|#(\d+))"))
            dropped.Add(m.Groups[1].Success ? m.Groups[1].Value[0] : (char)int.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture));
        return dropped;
    }

    /// <summary>What RemoveCompromisedTrustEntries decides for one PublicKey value: white space out, then the modulus as a substring.</summary>
    private static bool InstallerRuleMatches(string iss, string publicKeyValue)
    {
        HashSet<char> dropped = DroppedCharacters(iss);
        string stripped = new(publicKeyValue.Where(c => !dropped.Contains(c)).ToArray());
        return stripped.Contains(InstallerScript.Define(iss, "CompromisedKeyModulus"), StringComparison.Ordinal);
    }

    private static string Spell(string modulus, string spelling) => spelling switch
    {
        "canonical" => "<RSAKeyValue><Modulus>" + modulus + "</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>",
        "wrapped" => "<RSAKeyValue>\r\n  <Modulus>\r\n    " + string.Join("\r\n    ", modulus.Chunk(64).Select(c => new string(c))) + "\r\n  </Modulus>\r\n  <Exponent>AQAB</Exponent>\r\n</RSAKeyValue>",
        "namespaced" => "<RSAKeyValue xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><Modulus>" + modulus + "</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>",
        "prefixed" => "<ds:RSAKeyValue xmlns:ds=\"http://www.w3.org/2000/09/xmldsig#\"><ds:Modulus>" + modulus + "</ds:Modulus><ds:Exponent>AQAB</ds:Exponent></ds:RSAKeyValue>",
        "swapped" => "<RSAKeyValue><Exponent>AQAB</Exponent><Modulus>" + modulus + "</Modulus></RSAKeyValue>",
        _ => throw new ArgumentOutOfRangeException(nameof(spelling), spelling, "no such spelling"),
    };
}
