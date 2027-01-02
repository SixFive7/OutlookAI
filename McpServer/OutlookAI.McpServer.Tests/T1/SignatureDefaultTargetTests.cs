// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.FakeProfileAccountRegistry;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which entry of an Outlook profile a signature default goes to: the mail account, never the data file beside it.
/// <para>
/// A profile can hold both under one address. A POP3 account has a display name in <c>Account Name</c> and its address in
/// <c>Email</c>, and its data file (clsid {ED475414-...}) can have that address as its <c>Account Name</c>. A rule that goes by
/// <c>Account Name</c> writes the default on the data file, which Outlook does not read, and a read-back by the same rule calls
/// it set.
/// </para>
/// <para>
/// So a default is written to the account alone and read back from it. An address that no account has, or several have, is
/// refused before anything is written. No other kind of entry is written, even when it is handed in, and a default is not
/// reported as set when the entry that was written is no account.
/// </para>
/// <para>
/// No test here touches the real registry or the real Signatures folder: each has a
/// <see cref="FakeProfileAccountRegistry"/>, and the signature files go to a temp folder of the test.
/// </para>
/// </summary>
public sealed class SignatureDefaultTargetTests : IDisposable
{
    private const string Identity = "identity@vm.invalid";
    private const string Tier = "tier@vm.invalid";
    private const string SignatureName = "Identity";

    private const string LdapClsid = "{4DB5CBF2-3B77-4852-BC8E-BB81908861F3}";
    private const string HotmailClsid = "{4DB5CBF0-3B77-4852-BC8E-BB81908861F3}";

    private const string NewSig = SignatureDefaults.NewSignatureValueName;
    private const string ReplySig = SignatureDefaults.ReplyForwardSignatureValueName;

    /// <summary>The tier profile's account-manager key, as the live reader spells an entry's handle.</summary>
    private static readonly string AccountList =
        OutlookProfileRegistry.OutlookRootKeyPath + "\\" + OutlookProfileRegistry.ProfilesSubKeyName
        + "\\OutlookAI-Tier\\" + OutlookProfileRegistry.AccountsSubKeyName;

    private static readonly string TierAccountKey = AccountList + "\\00000001";
    private static readonly string TierDataFileKey = AccountList + "\\00000002";
    private static readonly string AddressBookKey = AccountList + "\\00000003";
    private static readonly string IdentityAccountKey = AccountList + "\\00000004";
    private static readonly string IdentityDataFileKey = AccountList + "\\00000005";

    private readonly TempSignatureFolder _folder = new();
    private readonly string _dir;

    public SignatureDefaultTargetTests()
    {
        _dir = _folder.Directory;
    }

    public void Dispose()
    {
        _folder.Dispose();
    }

    // ------------------------------------------------------------------ the rule

    [Theory]
    [InlineData(Pop3Clsid, null, ProfileEntryKind.MailAccount)]                                  // seen in a profile
    [InlineData("ed475411-b0d6-11d2-8c3b-00104b2a6676", null, ProfileEntryKind.MailAccount)]      // case and braces do not matter
    [InlineData(Imap4Clsid, null, ProfileEntryKind.MailAccount)]                                 // from Microsoft's documentation
    [InlineData(MapiServiceClsid, "MSEMS", ProfileEntryKind.MailAccount)]                        // seen: an Exchange account
    [InlineData(MapiServiceClsid, "MSUPST MS", ProfileEntryKind.DataFile)]                       // seen: a data file under its address
    [InlineData(MapiServiceClsid, "MSPST MS", ProfileEntryKind.DataFile)]
    [InlineData(MapiServiceClsid, "CONTAB", ProfileEntryKind.AddressBook)]                       // seen: the Outlook Address Book
    [InlineData(MapiServiceClsid, "EMABLT", ProfileEntryKind.AddressBook)]
    [InlineData(MapiServiceClsid, "MSPST AB", ProfileEntryKind.AddressBook)]
    [InlineData(LdapClsid, null, ProfileEntryKind.AddressBook)]                                  // from Microsoft's documentation
    [InlineData(MapiServiceClsid, "SOMETHING NEW", ProfileEntryKind.Unrecognized)]               // not known, so never written
    [InlineData(MapiServiceClsid, null, ProfileEntryKind.Unrecognized)]
    [InlineData(HotmailClsid, null, ProfileEntryKind.Unrecognized)]
    [InlineData("not a guid", null, ProfileEntryKind.Unrecognized)]
    [InlineData(null, null, ProfileEntryKind.Unrecognized)]
    public void ClassifyKind_TellsAccountsFromDataFilesAndAddressBooks_ByClassAndService(
        string? clsid, string? serviceName, ProfileEntryKind expected)
    {
        Assert.Equal(expected, ProfileAccountEntries.ClassifyKind(clsid, serviceName));
    }

    [Fact]
    public void Classify_APop3AccountIsKnownByItsEmail_NeverByItsAccountName()
    {
        // Its Account Name is a display name.
        ProfileAccountEntry measured = ProfileAccountEntries.Classify(
            IdentityAccountKey, Pop3(Identity, accountName: "OutlookAI identity sink"));
        Assert.Equal(ProfileEntryKind.MailAccount, measured.Kind);
        Assert.Equal(Identity, measured.Address);
        Assert.Equal("OutlookAI identity sink", measured.AccountName);

        // An Account Name that is itself an address, of another mailbox, does not count.
        Dictionary<string, object?> renamed = Pop3(Identity, accountName: "someone.else@vm.invalid");
        Assert.Equal(Identity, ProfileAccountEntries.Classify("k", renamed).Address);

        // Without an Email there is no address, so nothing matches it: the display name is never taken for one.
        Dictionary<string, object?> noEmail = Pop3(Identity);
        noEmail.Remove("Email");
        Assert.Null(ProfileAccountEntries.Classify("k", noEmail).Address);
    }

    [Fact]
    public void Classify_AnExchangeAccountWithNoEmail_IsKnownByItsAccountName()
    {
        // An Exchange account (MSEMS) has no Email value.
        ProfileAccountEntry exchange = ProfileAccountEntries.Classify("k", Exchange("hub@example.com"));
        Assert.Equal(ProfileEntryKind.MailAccount, exchange.Kind);
        Assert.Equal("hub@example.com", exchange.Address);

        // Under a name that is no address, nothing matches it, and it is refused.
        Assert.Null(ProfileAccountEntries.Classify("k", Exchange("Work")).Address);
    }

    [Fact]
    public void Classify_ADataFileNamedLikeAnAddress_IsADataFile_WithNoAddress()
    {
        ProfileAccountEntry dataFile = ProfileAccountEntries.Classify(IdentityDataFileKey, DataFile(Identity));

        Assert.Equal(ProfileEntryKind.DataFile, dataFile.Kind);
        Assert.Null(dataFile.Address);
        Assert.Equal(Identity, dataFile.AccountName);
    }

    [Fact]
    public void Classify_DecodesRegBinaryValues_AsWellAsRegSz()
    {
        ProfileAccountEntry entry = ProfileAccountEntries.Classify("k", new Dictionary<string, object?>
        {
            ["clsid"] = Pop3Clsid,
            ["Email"] = Encoding.Unicode.GetBytes(Identity + "\0"),
            ["New Signature"] = Encoding.Unicode.GetBytes(SignatureName + "\0"),
            ["Reply-Forward Signature"] = "   ",
        });

        Assert.Equal(Identity, entry.Address);
        Assert.Equal(SignatureName, entry.NewSignature);
        Assert.Null(entry.ReplyForwardSignature);
    }

    // ------------------------------------------------------------------ setting a default

    [Theory]
    [InlineData("new", new[] { NewSig })]
    [InlineData("reply", new[] { ReplySig })]
    [InlineData("both", new[] { NewSig, ReplySig })]
    public void TheWriteAndTheReadBackBothLandOnTheAccount(string scope, string[] valueNames)
    {
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles();

        ManageSignatureOutcome outcome = Manage(
            CreateWithDefault(Identity, scope), registry);

        Assert.Equal(Identity, outcome.DefaultSetForAccount);
        Assert.Equal(scope, outcome.DefaultSetScope);

        // Every write went to the POP3 account, 00000004, and nowhere else.
        Assert.Equal(valueNames.Select(v => (IdentityAccountKey, v, (object)SignatureName)), registry.Writes);
        Assert.All(valueNames, v => Assert.Equal(SignatureName, registry.Get(IdentityAccountKey, v)));
        Assert.Null(registry.Get(IdentityDataFileKey, NewSig));
        Assert.Null(registry.Get(IdentityDataFileKey, ReplySig));

        // list_signatures reads the same entry back: both accounts by their Email, no data file, no address book.
        IReadOnlyList<ProfileAccountEntry> assignments = MailAccounts(registry);
        Assert.Equal(new[] { Tier, Identity }, assignments.Select(a => a.Address));
        Assert.Equal(scope == "reply" ? null : SignatureName, assignments[1].NewSignature);
        Assert.Equal(scope == "new" ? null : SignatureName, assignments[1].ReplyForwardSignature);
        Assert.Null(assignments[0].NewSignature);
    }

    [Fact]
    public void AnExchangeAccountWithNoEmail_IsWrittenOnItsOwnEntry()
    {
        // The Outlook Address Book, then Exchange accounts, which have no Email value.
        string hub = AccountList + "\\00000002";
        FakeProfileAccountRegistry registry = TierRegistry()
            .Add(AccountList + "\\00000001", Wrapper("CONTAB", "Outlook Address Book"))
            .Add(hub, Exchange("hub@example.com"))
            .Add(AccountList + "\\00000003", Exchange("other@example.com"));

        ManageSignatureOutcome outcome = Manage(
            CreateWithDefault("HUB@example.com", "both"), registry);

        Assert.Equal("hub@example.com", outcome.DefaultSetForAccount);
        Assert.Equal(new[] { (hub, NewSig, (object)SignatureName), (hub, ReplySig, SignatureName) }, registry.Writes);
    }

    // ------------------------------------------------------------------ refusals

    [Fact]
    public void Refuses_WhenOnlyADataFileCarriesTheAddress_AndTouchesNothing()
    {
        // The data file is in the profile and its account is not, so the address is there only as a data file's name.
        FakeProfileAccountRegistry registry = TierRegistry()
            .Add(TierAccountKey, Pop3(Tier, accountName: "OutlookAI tier sink"))
            .Add(IdentityDataFileKey, DataFile(Identity));

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(
            CreateWithDefault(Identity, "new"), registry));

        Assert.Contains("is not a mail account of Outlook profile 'OutlookAI-Tier'", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("data file", refusal.Message, StringComparison.Ordinal);
        Assert.Contains(Tier, refusal.Message, StringComparison.Ordinal);
        Assert.Empty(registry.Writes);
        Assert.False(File.Exists(Path.Combine(_dir, SignatureName + ".htm")), "the refusal must come before any file work");
    }

    [Fact]
    public void Refuses_WhenTwoMailAccountsCarryTheAddress_AndPicksNeither()
    {
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles()
            .Add(AccountList + "\\00000006", Imap(Identity));

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(
            CreateWithDefault(Identity, "new"), registry));

        Assert.Contains("2 mail accounts", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("00000004", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("00000006", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(registry.Writes);
        Assert.False(File.Exists(Path.Combine(_dir, SignatureName + ".htm")), "the refusal must come before any file work");
    }

    [Theory]
    [InlineData("identity")]                    // a substring of the address
    [InlineData("vm.invalid")]
    [InlineData("OutlookAI identity sink")]     // the account's Account Name - a display name
    [InlineData("identity@vm.invalid.test")]    // a longer address that contains it
    public void Refuses_AnythingButTheWholeAddress(string account)
    {
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles();

        Assert.Throws<ArgumentException>(() => Manage(
            CreateWithDefault(account, "new"), registry));

        Assert.Empty(registry.Writes);
    }

    /// <summary>It lists the two accounts by their Email, and writes on an entry only while that is still the account it was.</summary>
    [Fact]
    public void TheStoreItself_ChangesADefaultOnlyOfAMailAccount_ThatIsStillThere()
    {
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles();
        SignatureDefaults store = new SignatureDefaults(registry);
        IReadOnlyList<ProfileAccountEntry> accounts = store.ReadAccounts();
        Assert.Equal(new[] { (TierAccountKey, Tier), (IdentityAccountKey, Identity) }, accounts.Select(r => (r.Key, r.Address!)));

        foreach ((string key, string says) in new[] { (IdentityDataFileKey, "data file"), (AddressBookKey, "address book"), (AccountList + "\\00000099", "no longer") })
        {
            ProfileAccountEntry known = Assert.Single(new SignatureDefaults(new FakeProfileAccountRegistry().Add(key, Pop3(Identity))).ReadAccounts());
            foreach (string? name in new[] { SignatureName, null })
            {
                Assert.Contains(says, Assert.Throws<InvalidOperationException>(() => store.Change(known, reply: false, name)).Message, StringComparison.Ordinal);
            }
        }

        Assert.Empty(registry.Writes);
        Assert.Empty(registry.Deletes);

        store.Change(accounts[1], reply: true, SignatureName);
        Assert.Equal(new[] { (IdentityAccountKey, ReplySig, (object)SignatureName) }, registry.Writes);
    }

    // ------------------------------------------------------------------ the read-back

    [Fact]
    public void ReadBack_WillNotConfirmAWrite_OnAnEntryThatIsADataFileByThen()
    {
        // Outlook can change the profile between the look at the entry and the write.
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles();
        registry.BeforeWrite = () => registry.Add(IdentityAccountKey, DataFile(Identity));

        OperationOutcomeException failure = Assert.Throws<SignatureChangeException>(() => Manage(CreateWithDefault(Identity, "new"), registry));

        Assert.Equal(new[] { (IdentityAccountKey, NewSig, (object)SignatureName) }, registry.Writes);
        Assert.Equal(MutationOutcome.Applied, failure.Outcome);
        Assert.Contains("NOT reported as set", failure.Message, StringComparison.Ordinal);
        Assert.Contains("data file", failure.Message, StringComparison.Ordinal);
        Assert.Contains("00000004", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ReadBack_WillNotConfirmAWriteThatNeverLanded()
    {
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles();
        registry.DropsWrites = true;

        OperationOutcomeException failure = Assert.Throws<SignatureChangeException>(() => Manage(
            CreateWithDefault(Identity, "new"), registry));

        Assert.Equal(MutationOutcome.Applied, failure.Outcome);
        Assert.Contains("NOT reported as set", failure.Message, StringComparison.Ordinal);
        Assert.Contains("reads nothing", failure.Message, StringComparison.Ordinal);
        Assert.Contains("00000004", failure.Message, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ deleting

    [Fact]
    public void Delete_ClearsTheAccountsDanglingDefault_AndNeverWritesTheDataFile()
    {
        // A stray default on the data file, and the real one on the account.
        FakeProfileAccountRegistry registry = TwoAccountsWithDataFiles();
        registry.Set(IdentityDataFileKey, NewSig, SignatureName);
        registry.Set(IdentityAccountKey, NewSig, SignatureName);
        File.WriteAllText(Path.Combine(_dir, SignatureName + ".htm"), "<html><body><p>old</p></body></html>");

        ManageSignatureOutcome outcome = Manage(
            new ManageSignatureRequest { Action = "delete", Name = SignatureName }, registry);

        Assert.Equal(new[] { ("OutlookAI-Tier", Identity, "new") }, outcome.DefaultsCleared!.Select(c => (c.Profile, c.Account, c.Scope)));
        Assert.Equal(new[] { (IdentityAccountKey, NewSig) }, registry.Deletes);
        Assert.Null(registry.Get(IdentityAccountKey, NewSig));

        // Not an account, so not written, not even to tidy up. Outlook does not read it.
        Assert.Equal(SignatureName, registry.Get(IdentityDataFileKey, NewSig));
    }

    // ------------------------------------------------------------------ helpers

    private ManageSignatureOutcome Manage(ManageSignatureRequest request, FakeRegistry registry)
    {
        return SignatureManager.Manage(request, _dir, _folder.BackupRoot, registry.With(new FakeSignatureSettings()));
    }

    private static ManageSignatureRequest CreateWithDefault(string account, string scope)
    {
        return new ManageSignatureRequest
        {
            Action = "create",
            Name = SignatureName,
            BodyText = "OutlookAI testbed identity account.",
            DefaultForProfile = "OutlookAI-Tier",
            DefaultForAccount = account,
            DefaultForScope = scope,
        };
    }

    /// <summary>The mail accounts as list_signatures reads them back: every entry classified, mail accounts only.</summary>
    private static IReadOnlyList<ProfileAccountEntry> MailAccounts(IWindowsRegistry registry)
    {
        return ProfileAccountEntries.ReadAll(registry).Where(e => e.Kind == ProfileEntryKind.MailAccount).ToList();
    }

    /// <summary>No entry yet, and OutlookAI-Tier as the default profile.</summary>
    private static FakeProfileAccountRegistry TierRegistry() => new() { DefaultProfile = "OutlookAI-Tier" };

    /// <summary>
    /// A profile with two POP3 accounts, each with a data file named after its address, and the Outlook Address Book. All values
    /// are REG_SZ, as Office LTSC 2024 (16.0.17932) has them in such a profile.
    /// </summary>
    private static FakeProfileAccountRegistry TwoAccountsWithDataFiles()
    {
        return TierRegistry()
            .Add(TierAccountKey, Pop3(Tier, accountName: "OutlookAI tier sink"))
            .Add(TierDataFileKey, DataFile(Tier))
            .Add(AddressBookKey, Wrapper("CONTAB", "Outlook Address Book"))
            .Add(IdentityAccountKey, Pop3(Identity, accountName: "OutlookAI identity sink"))
            .Add(IdentityDataFileKey, DataFile(Identity));
    }

    private static Dictionary<string, object?> Wrapper(string serviceName, string accountName)
    {
        return new Dictionary<string, object?>
        {
            ["clsid"] = MapiServiceClsid,
            ["Service Name"] = serviceName,
            ["Account Name"] = accountName,
        };
    }
}
