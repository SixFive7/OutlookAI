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
/// it set. <see cref="PreFixRule"/> is that rule, and the control shows what it does.
/// </para>
/// <para>
/// So a default is written to the account alone and read back from it. An address that no account has, or several have, is
/// refused before anything is written. No other kind of entry is written, even when it is handed in, and a default is not
/// reported as set when the entry that was written is no account.
/// </para>
/// <para>
/// No test here touches the real registry or the real Signatures folder: every store runs over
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

    private const string NewSig = SignatureManager.NewSignatureValueName;
    private const string ReplySig = SignatureManager.ReplyForwardSignatureValueName;

    /// <summary>The tier profile's account-manager key, as the live reader spells an entry's handle.</summary>
    private static readonly string AccountList =
        OutlookProfileRegistry.OutlookRootKeyPath + "\\" + OutlookProfileRegistry.ProfilesSubKeyName
        + "\\OutlookAI-Tier\\" + OutlookProfileRegistry.AccountsSubKeyName;

    private static readonly string TierAccountKey = AccountList + "\\00000001";
    private static readonly string TierDataFileKey = AccountList + "\\00000002";
    private static readonly string AddressBookKey = AccountList + "\\00000003";
    private static readonly string IdentityAccountKey = AccountList + "\\00000004";
    private static readonly string IdentityDataFileKey = AccountList + "\\00000005";

    private readonly string _dir;
    private readonly string _backupRoot;

    public SignatureDefaultTargetTests()
    {
        string root = Path.Combine(Path.GetTempPath(), "OutlookAI-SigDefaultTargetTests-" + Guid.NewGuid().ToString("N"));
        _dir = Path.Combine(root, "Signatures");
        _backupRoot = Path.Combine(root, "backups");
        Directory.CreateDirectory(_dir);
    }

    public void Dispose()
    {
        try
        {
            Directory.Delete(Path.GetDirectoryName(_dir)!, recursive: true);
        }
        catch (IOException)
        {
        }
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
            IdentityAccountKey, Pop3Account("OutlookAI identity sink", Identity, "identity"));
        Assert.Equal(ProfileEntryKind.MailAccount, measured.Kind);
        Assert.Equal(Identity, measured.Address);
        Assert.Equal("OutlookAI identity sink", measured.AccountName);

        // An Account Name that is itself an address, of another mailbox, does not count.
        Dictionary<string, object?> renamed = Pop3Account("someone.else@vm.invalid", Identity, "identity");
        Assert.Equal(Identity, ProfileAccountEntries.Classify("k", renamed).Address);

        // Without an Email there is no address, so nothing matches it: the display name is never taken for one.
        Dictionary<string, object?> noEmail = Pop3Account(Identity, Identity, "identity");
        noEmail.Remove("Email");
        Assert.Null(ProfileAccountEntries.Classify("k", noEmail).Address);
    }

    [Fact]
    public void Classify_AnExchangeAccountWithNoEmail_IsKnownByItsAccountName()
    {
        // An Exchange account (MSEMS) has no Email value.
        ProfileAccountEntry exchange = ProfileAccountEntries.Classify("k", Wrapper("MSEMS", "hub@example.com"));
        Assert.Equal(ProfileEntryKind.MailAccount, exchange.Kind);
        Assert.Equal("hub@example.com", exchange.Address);

        // Under a name that is no address, nothing matches it, and it is refused.
        Assert.Null(ProfileAccountEntries.Classify("k", Wrapper("MSEMS", "Work")).Address);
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

    // ------------------------------------------------------------------ the control

    [Fact]
    public void Control_ThePreFixRule_OnTheMeasuredProfile_WritesTheDataFile_AndItsReadBackReportsSuccess()
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile();

        // It does not see the identity account, whose Account Name has no '@', and finds the identity data file under the address.
        Assert.DoesNotContain(PreFixRule.Accounts(registry), r => r.Key == IdentityAccountKey);
        string? target = PreFixRule.SelectTarget(registry, Identity);
        Assert.Equal(IdentityDataFileKey, target);

        // What a writer does with that choice.
        registry.SetString(target!, NewSig, SignatureName);

        // A read-back by the same rule says that the default is set...
        (string Key, string Account, string? NewSignature) reported =
            Assert.Single(PreFixRule.Accounts(registry), r => r.Account == Identity);
        Assert.Equal(SignatureName, reported.NewSignature);

        // ...while the account Outlook sends from has none.
        Assert.Null(registry.Value(IdentityAccountKey, NewSig));

        // The product's own read-back, on the same state, does not confirm it.
        ProfileAccountEntry identity = Assert.Single(MailAccounts(registry), a => a.Address == Identity);
        Assert.Null(identity.NewSignature);
    }

    // ------------------------------------------------------------------ setting a default

    [Theory]
    [InlineData("new", new[] { NewSig })]
    [InlineData("reply", new[] { ReplySig })]
    [InlineData("both", new[] { NewSig, ReplySig })]
    public void Fixed_OnTheMeasuredProfile_TheWriteAndTheReadBackBothLandOnTheAccount(string scope, string[] valueNames)
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile();

        ManageSignatureOutcome outcome = Manage(
            CreateWithDefault(Identity, scope), new ProfileSignatureDefaultsStore(registry));

        Assert.Equal(Identity, outcome.DefaultSetForAccount);
        Assert.Equal(scope, outcome.DefaultSetScope);

        // Every write went to the POP3 account, 00000004, and nowhere else.
        Assert.Equal(valueNames.Select(v => (IdentityAccountKey, v, SignatureName)), registry.Sets);
        Assert.All(valueNames, v => Assert.Equal(SignatureName, registry.Value(IdentityAccountKey, v)));
        Assert.Null(registry.Value(IdentityDataFileKey, NewSig));
        Assert.Null(registry.Value(IdentityDataFileKey, ReplySig));

        // list_signatures reads the same entry back: both accounts by their Email, no data file, no address book.
        IReadOnlyList<ProfileAccountEntry> assignments = MailAccounts(registry);
        Assert.Equal(new[] { Tier, Identity }, assignments.Select(a => a.Address));
        Assert.Equal(scope == "reply" ? null : SignatureName, assignments[1].NewSignature);
        Assert.Equal(scope == "new" ? null : SignatureName, assignments[1].ReplyForwardSignature);
        Assert.Null(assignments[0].NewSignature);
    }

    [Fact]
    public void Fixed_AnExchangeAccountWithNoEmail_IsWrittenOnItsOwnEntry()
    {
        // The Outlook Address Book, then Exchange accounts, which have no Email value.
        string hub = AccountList + "\\00000002";
        FakeProfileAccountRegistry registry = TierRegistry()
            .Add(AccountList + "\\00000001", Wrapper("CONTAB", "Outlook Address Book"))
            .Add(hub, Wrapper("MSEMS", "hub@example.com"))
            .Add(AccountList + "\\00000003", Wrapper("MSEMS", "other@example.com"));

        ManageSignatureOutcome outcome = Manage(
            CreateWithDefault("HUB@example.com", "both"), new ProfileSignatureDefaultsStore(registry));

        Assert.Equal("hub@example.com", outcome.DefaultSetForAccount);
        Assert.Equal(new[] { (hub, NewSig, SignatureName), (hub, ReplySig, SignatureName) }, registry.Sets);
    }

    // ------------------------------------------------------------------ refusals

    [Fact]
    public void Refuses_WhenOnlyADataFileCarriesTheAddress_AndTouchesNothing()
    {
        // The data file is in the profile and its account is not, so the address is there only as a data file's name.
        FakeProfileAccountRegistry registry = TierRegistry()
            .Add(TierAccountKey, Pop3Account("OutlookAI tier sink", Tier, "tier"))
            .Add(IdentityDataFileKey, DataFile(Identity));

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(
            CreateWithDefault(Identity, "new"), new ProfileSignatureDefaultsStore(registry)));

        Assert.Contains("is not a mail account of Outlook profile 'OutlookAI-Tier'", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("data file", refusal.Message, StringComparison.Ordinal);
        Assert.Contains(Tier, refusal.Message, StringComparison.Ordinal);
        Assert.Empty(registry.Sets);
        Assert.False(File.Exists(Path.Combine(_dir, SignatureName + ".htm")), "the refusal must come before any file work");
    }

    [Fact]
    public void Refuses_WhenTwoMailAccountsCarryTheAddress_AndPicksNeither()
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile()
            .Add(AccountList + "\\00000006", ImapAccount("identity over IMAP", Identity));

        ArgumentException refusal = Assert.Throws<ArgumentException>(() => Manage(
            CreateWithDefault(Identity, "new"), new ProfileSignatureDefaultsStore(registry)));

        Assert.Contains("2 mail accounts", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("00000004", refusal.Message, StringComparison.Ordinal);
        Assert.Contains("00000006", refusal.Message, StringComparison.Ordinal);
        Assert.Empty(registry.Sets);
        Assert.False(File.Exists(Path.Combine(_dir, SignatureName + ".htm")), "the refusal must come before any file work");
    }

    [Theory]
    [InlineData("identity")]                    // a substring of the address
    [InlineData("vm.invalid")]
    [InlineData("OutlookAI identity sink")]     // the account's Account Name - a display name
    [InlineData("identity@vm.invalid.test")]    // a longer address that contains it
    public void Refuses_AnythingButTheWholeAddress(string account)
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile();

        Assert.Throws<ArgumentException>(() => Manage(
            CreateWithDefault(account, "new"), new ProfileSignatureDefaultsStore(registry)));

        Assert.Empty(registry.Sets);
    }

    [Fact]
    public void TheStoreItself_WritesAndClearsOnlyTheTwoDefaultValues_OfAMailAccount()
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile();
        ProfileSignatureDefaultsStore store = new ProfileSignatureDefaultsStore(registry);

        InvalidOperationException dataFile = Assert.Throws<InvalidOperationException>(
            () => store.WriteDefault(IdentityDataFileKey, NewSig, SignatureName));
        Assert.Contains("data file", dataFile.Message, StringComparison.Ordinal);

        InvalidOperationException addressBook = Assert.Throws<InvalidOperationException>(
            () => store.ClearDefault(AddressBookKey, ReplySig));
        Assert.Contains("address book", addressBook.Message, StringComparison.Ordinal);

        Assert.Throws<ArgumentException>(() => store.WriteDefault(IdentityAccountKey, "Account Name", SignatureName));
        Assert.Throws<InvalidOperationException>(() => store.WriteDefault(AccountList + "\\00000099", NewSig, SignatureName));

        Assert.Empty(registry.Sets);
        Assert.Empty(registry.Deletes);

        // What it does list: the two accounts, by Email - never the data files or the address book.
        Assert.Equal(
            new[] { (TierAccountKey, Tier), (IdentityAccountKey, Identity) },
            store.ReadAccounts().Select(r => (r.AccountKey, r.Account)));
    }

    // ------------------------------------------------------------------ the read-back

    [Fact]
    public void ReadBack_WillNotConfirmAWriteThatLandedOnADataFile_EvenWithTheBrokenSelectionPluggedBackIn()
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile();

        OperationOutcomeException failure = Assert.Throws<SignatureChangeException>(() => Manage(
            CreateWithDefault(Identity, "new"), new PreFixSelectionStore(registry)));

        // The store wrote the data file, as its rule does...
        Assert.Equal(new[] { (IdentityDataFileKey, NewSig, SignatureName) }, registry.Sets);

        // ...and the read-back refused to call it set, and said what the entry is.
        Assert.Equal(MutationOutcome.Applied, failure.Outcome);
        Assert.Contains("NOT reported as set", failure.Message, StringComparison.Ordinal);
        Assert.Contains("data file", failure.Message, StringComparison.Ordinal);
        Assert.Contains("00000005", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ReadBack_WillNotConfirmAWriteThatNeverLanded()
    {
        FakeProfileAccountRegistry registry = MeasuredTierProfile();
        registry.DropWrites = true;

        OperationOutcomeException failure = Assert.Throws<SignatureChangeException>(() => Manage(
            CreateWithDefault(Identity, "new"), new ProfileSignatureDefaultsStore(registry)));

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
        FakeProfileAccountRegistry registry = MeasuredTierProfile();
        registry.SetString(IdentityDataFileKey, NewSig, SignatureName);
        registry.SetString(IdentityAccountKey, NewSig, SignatureName);
        registry.Sets.Clear();
        File.WriteAllText(Path.Combine(_dir, SignatureName + ".htm"), "<html><body><p>old</p></body></html>");

        ManageSignatureOutcome outcome = Manage(
            new ManageSignatureRequest { Action = "delete", Name = SignatureName }, new ProfileSignatureDefaultsStore(registry));

        Assert.Equal(new[] { ("OutlookAI-Tier", Identity, "new") }, outcome.DefaultsCleared!.Select(c => (c.Profile, c.Account, c.Scope)));
        Assert.Equal(new[] { (IdentityAccountKey, NewSig) }, registry.Deletes);
        Assert.Null(registry.Value(IdentityAccountKey, NewSig));

        // Not an account, so not written, not even to tidy up. Outlook does not read it.
        Assert.Equal(SignatureName, registry.Value(IdentityDataFileKey, NewSig));
    }

    // ------------------------------------------------------------------ helpers

    private ManageSignatureOutcome Manage(ManageSignatureRequest request, ISignatureDefaultsStore store)
    {
        return SignatureManager.Manage(request, _dir, _backupRoot, store, settings: new FakeSignatureSettings());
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
    private static IReadOnlyList<ProfileAccountEntry> MailAccounts(IProfileAccountRegistry registry)
    {
        return ProfileAccountEntries.ReadAll(registry).Where(e => e.Kind == ProfileEntryKind.MailAccount).ToList();
    }

    /// <summary>No entry yet, and OutlookAI-Tier as the default profile.</summary>
    private static FakeProfileAccountRegistry TierRegistry() => new() { DefaultProfile = "OutlookAI-Tier" };

    /// <summary>
    /// A profile with two POP3 accounts, each with a data file named after its address, and the Outlook Address Book. All values
    /// are REG_SZ, as Office LTSC 2024 (16.0.17932) has them in such a profile.
    /// </summary>
    private static FakeProfileAccountRegistry MeasuredTierProfile()
    {
        return TierRegistry()
            .Add(TierAccountKey, Pop3Account("OutlookAI tier sink", Tier, "tier"))
            .Add(TierDataFileKey, DataFile(Tier))
            .Add(AddressBookKey, Wrapper("CONTAB", "Outlook Address Book"))
            .Add(IdentityAccountKey, Pop3Account("OutlookAI identity sink", Identity, "identity"))
            .Add(IdentityDataFileKey, DataFile(Identity));
    }

    private static Dictionary<string, object?> Pop3Account(string accountName, string email, string user)
    {
        return new Dictionary<string, object?>
        {
            ["clsid"] = Pop3Clsid,
            ["Account Name"] = accountName,
            ["Email"] = email,
            ["POP3 Server"] = "127.0.0.1",
            ["POP3 User"] = user,
            ["SMTP Server"] = "127.0.0.1",
        };
    }

    private static Dictionary<string, object?> ImapAccount(string accountName, string email)
    {
        return new Dictionary<string, object?>
        {
            ["clsid"] = Imap4Clsid,
            ["Account Name"] = accountName,
            ["Email"] = email,
            ["IMAP Server"] = "127.0.0.1",
            ["SMTP Server"] = "127.0.0.1",
        };
    }

    private static Dictionary<string, object?> DataFile(string storeName)
    {
        return Wrapper("MSUPST MS", storeName);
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

    /// <summary>
    /// A rule that takes every entry with an '@' in its <c>Account Name</c> for the mail account of that address, whatever its
    /// clsid, and picks the first one. This is the fault the tests here keep away, for the control; no code of the product.
    /// </summary>
    private static class PreFixRule
    {
        public static IReadOnlyList<(string Key, string Account, string? NewSignature)> Accounts(IProfileAccountRegistry registry)
        {
            List<(string Key, string Account, string? NewSignature)> rows = new();
            foreach (ProfileRegistryEntry entry in registry.ReadEntries())
            {
                string? address = OutlookProfileRegistry.Text(
                    entry.Values.TryGetValue("Account Name", out object? a) ? a : null);
                if (address == null || address.IndexOf('@') < 0)
                {
                    continue;
                }

                string? signature = OutlookProfileRegistry.Text(
                    entry.Values.TryGetValue("New Signature", out object? n) ? n : null);
                rows.Add((entry.Key, address.Trim(), string.IsNullOrWhiteSpace(signature) ? null : signature.Trim()));
            }

            return rows;
        }

        public static string? SelectTarget(IProfileAccountRegistry registry, string address)
        {
            return Accounts(registry)
                .Where(r => string.Equals(r.Account, address, StringComparison.OrdinalIgnoreCase))
                .Select(r => r.Key)
                .FirstOrDefault();
        }
    }

    /// <summary>
    /// A store that picks the entry by <see cref="PreFixRule"/> and writes it unguarded, but reads it back as the product does: so
    /// the read-back has a write on a data file in front of it.
    /// </summary>
    private sealed class PreFixSelectionStore : ISignatureDefaultsStore
    {
        private readonly FakeProfileAccountRegistry _registry;
        private readonly ProfileSignatureDefaultsStore _fixedReader;

        public PreFixSelectionStore(FakeProfileAccountRegistry registry)
        {
            _registry = registry;
            _fixedReader = new ProfileSignatureDefaultsStore(registry);
        }

        public IReadOnlyList<SignatureDefaultsRow> ReadAccounts()
        {
            return PreFixRule.Accounts(_registry)
                .Select(r => new SignatureDefaultsRow(r.Key, r.Account, r.NewSignature, null))
                .ToList();
        }

        public ProfileList ReadProfiles()
        {
            return _registry.ReadProfiles();
        }

        public ProfileAccountEntry? ReadEntry(string accountKey)
        {
            return _fixedReader.ReadEntry(accountKey);
        }

        public void WriteDefault(string accountKey, string valueName, string signatureName)
        {
            _registry.SetString(accountKey, valueName, signatureName);
        }

        public void ClearDefault(string accountKey, string valueName)
        {
            _registry.DeleteValue(accountKey, valueName);
        }
    }
}
