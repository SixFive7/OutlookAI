// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds <c>Testbed/live-test-settings.template.json</c>, the committed template from which a test guest's settings for
/// the live tests are made, to the loader of those settings, so that the two cannot part.
/// <para>
/// <c>Testbed/host/New-LiveTestSettings.ps1</c> renders the template for one guest from that guest's section of
/// <c>Testbed/testbed.json</c>, and <c>Tools/Checks/check-testbed-references.ps1</c> check 8 holds the template's
/// fields to the documented example's. Neither can tell whether the result still loads. So this class renders the template
/// by the script's own rule and hands the result to <see cref="LiveTestSettings.Parse"/>, and then to
/// <see cref="TripwireWatchSoundness.Require"/>, the gate that <see cref="LiveStoreCountTripwire.EnsureBaseline"/> applies
/// before its first call to Outlook.
/// </para>
/// <para>
/// The script refuses what the live tests would refuse, before anything goes to a guest, so the two have to know the same
/// rules. <c>Testbed/live-test-settings.refused.json</c> has settings for each, and both sides are driven with it: the
/// loader here, the script in its own self-test.
/// </para>
/// <para>
/// Two mistakes in the lists of stores are not refused. A store in <c>expectedStoreDisplayNames</c> that is no
/// bystander may get identity drafts, which is what the identity account needs; it is refused only when it leaves the
/// census nothing it could fail on. A bystander that is missing from that list is watched all the same, because
/// <see cref="LiveStoreCountTripwire.WatchedStores"/> adds it. The script is stricter for guests.
/// </para>
/// <para>
/// Made-up names only. The values are committed, in <c>Testbed/testbed.json</c> and
/// <c>Testbed/live-test-settings.synthetic.json</c>. No settings file of this machine is read, and nothing touches
/// Outlook or a mailbox.
/// </para>
/// </summary>
public sealed class LiveTestSettingsTemplateTests
{
    private const string Hub = "hub@render.invalid";
    private const string CorpusStore = "Synthetic Corpus";
    private const string Bystander = "bystander@render.invalid";
    private const string Identity = "identity@render.invalid";

    /// <summary>Every placeholder in testbed.json begins with this; the renderer refuses a section holding one.</summary>
    private const string PlaceholderMarker = "<FILL";

    /// <summary>How many token fields the template has. The renderer's self-test and check 8 count the same.</summary>
    private const int TemplateFieldCount = 24;

    /// <summary>The synthetic guest's manifest of its hub's population.</summary>
    private const string HubManifest = @"C:\OutlookAI-Q5\corpus-hub-synthetic.jsonl";

    private readonly ITestOutputHelper _output;

    public LiveTestSettingsTemplateTests(ITestOutputHelper output)
    {
        _output = output;
    }

    // ------------------------------------------------------------------------------ plumbing

    private static string TemplateText()
    {
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "live-test-settings.template.json");
        Assert.True(File.Exists(path), "the committed settings template is missing: " + path);
        return File.ReadAllText(path);
    }

    /// <summary>
    /// The values of an indexed guest with four stores: hub, corpus, a plain bystander, and an identity account that
    /// stands neither in the list of bystanders nor in that of indexed stores. They are in a committed file that the
    /// self-test of <c>Testbed/host/New-LiveTestSettings.ps1</c> uses too. Read anew for every caller, because a caller
    /// may change them.
    /// </summary>
    private static JsonObject SyntheticValues()
    {
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "live-test-settings.synthetic.json");
        Assert.True(File.Exists(path), "the synthetic guest's values are missing: " + path);
        return JsonNode.Parse(File.ReadAllText(path))!.AsObject();
    }

    /// <summary>
    /// The renderer's rule: a token is replaced, quotes included, by the JSON value at the path it spells; a block
    /// whose value is null is left out; notes are not carried over. It asserts that every token spells its own path,
    /// because a token in the wrong place would put a plausible value in the wrong field.
    /// </summary>
    private static string Render(string templateJson, JsonObject values)
    {
        JsonObject template = JsonNode.Parse(templateJson)!.AsObject();
        return RenderObject(template, values, string.Empty).ToJsonString();
    }

    private static JsonObject RenderObject(JsonObject template, JsonObject values, string prefix)
    {
        JsonObject rendered = new();
        foreach (KeyValuePair<string, JsonNode?> entry in template)
        {
            if (entry.Key.StartsWith('_'))
            {
                continue;
            }

            string path = prefix.Length == 0 ? entry.Key : prefix + "." + entry.Key;
            Assert.True(values.TryGetPropertyValue(entry.Key, out JsonNode? value), "no value for " + path);

            if (entry.Value is JsonObject block)
            {
                if (value is null)
                {
                    continue;
                }

                rendered[entry.Key] = RenderObject(block, value.AsObject(), path);
                continue;
            }

            Assert.Equal("{{" + path + "}}", entry.Value!.GetValue<string>());
            rendered[entry.Key] = value?.DeepClone();
        }

        return rendered;
    }

    private static LiveTestSettings Load(JsonObject values)
    {
        return LiveTestSettings.Parse(Render(TemplateText(), values));
    }

    /// <summary>What a live run does with its settings file before any call to Outlook: reads it, and refuses it or not.</summary>
    private static void StartTheTier(string json)
    {
        LiveTestSettings settings = LiveTestSettings.Parse(json);
        LiveTestSettings.RefuseTheWorkstation(settings);
        Admit(settings);
    }

    /// <summary>A refusal in the source of the loader, and the words of it that do not depend on the settings.</summary>
    private static readonly Regex Refusal = new(
        @"throw new InvalidOperationException\(.*?\);", RegexOptions.Singleline | RegexOptions.CultureInvariant);

    private static readonly Regex Words = new(@"""(?<words>(?:[^""\\]|\\.)*)""", RegexOptions.CultureInvariant);

    /// <summary>The committed list of settings that the live tests refuse. The renderer's self-test reads it too.</summary>
    private static JsonObject RefusedList()
    {
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "live-test-settings.refused.json");
        Assert.True(File.Exists(path), "the list of refused settings is missing: " + path);
        return JsonNode.Parse(File.ReadAllText(path))!.AsObject();
    }

    /// <summary>The two groups of the list, by what their changes are made to.</summary>
    private static readonly string[] Groups = { "guest", "exchange" };

    public static TheoryData<string> RefusedGroups() => new(Groups);

    public static TheoryData<string> RefusedNames() => new(Refused().Select(r => r.What));

    /// <summary>The good settings a group's changes are made to: the synthetic guest's, or the Exchange VM's in the list itself.</summary>
    private static JsonObject StartOf(string group)
    {
        return group == "guest"
            ? JsonNode.Parse(Render(TemplateText(), SyntheticValues()))!.AsObject()
            : RefusedList()["exchangeSettings"]!.DeepClone().AsObject();
    }

    private static IReadOnlyList<(string What, JsonObject Settings, string Tier)> Refused()
    {
        List<(string, JsonObject, string)> refused = new();
        foreach (string group in Groups)
        {
            foreach (JsonNode? entry in RefusedList()[group]!.AsArray())
            {
                JsonObject settings = StartOf(group);
                foreach (KeyValuePair<string, JsonNode?> change in entry!["set"]?.AsObject() ?? new JsonObject())
                {
                    (JsonObject holder, string field) = At(settings, change.Key);
                    holder[field] = change.Value?.DeepClone();
                }

                foreach (JsonNode? path in entry["remove"]?.AsArray() ?? new JsonArray())
                {
                    (JsonObject holder, string field) = At(settings, path!.GetValue<string>());
                    Assert.True(holder.Remove(field), "nothing to remove at " + path);
                }

                refused.Add((group + ": " + entry["what"]!.GetValue<string>(), settings, entry["tier"]!.GetValue<string>()));
            }
        }

        return refused;
    }

    /// <summary>The object that holds the field at a path of one or two names, and the field's own name.</summary>
    private static (JsonObject Holder, string Field) At(JsonObject settings, string path)
    {
        string[] names = path.Split('.');
        return names.Length == 1 ? (settings, path) : (settings[names[0]]!.AsObject(), names[1]);
    }

    /// <summary>The gate that EnsureBaseline applies before any call to Outlook, with the arguments it uses.</summary>
    private static TripwireWatchReport Admit(LiveTestSettings settings)
    {
        return TripwireWatchSoundness.Require(
            LiveStoreCountTripwire.WatchedStores(settings),
            LiveStoreWriteGuard.Build(settings),
            settings.BystanderStoreDisplayNames);
    }

    private static bool HoldsPlaceholder(JsonNode? node)
    {
        return node switch
        {
            JsonObject obj => obj.Any(p => !p.Key.StartsWith('_') && HoldsPlaceholder(p.Value)),
            JsonArray array => array.Any(HoldsPlaceholder),
            JsonValue value => value.TryGetValue(out string? text)
                && text.StartsWith(PlaceholderMarker, StringComparison.OrdinalIgnoreCase),
            _ => false,
        };
    }

    private static JsonObject Guests()
    {
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json");
        JsonObject testbed = JsonNode.Parse(File.ReadAllText(path))!.AsObject();
        return Assert.IsType<JsonObject>(testbed["liveTestSettings"]);
    }

    /// <summary>
    /// True for the section of the Exchange test VM: the one that testbed.json's <c>exchangeVm</c> names. It must also
    /// be the one section with an Exchange machine profile, so that the two records cannot part.
    /// </summary>
    private static bool IsTheExchangeVm(KeyValuePair<string, JsonNode?> section)
    {
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json");
        string? exchangeVm = JsonNode.Parse(File.ReadAllText(path))!["exchangeVm"]?["vmName"]?.GetValue<string>();
        bool named = exchangeVm != null && string.Equals(section.Key, exchangeVm, StringComparison.Ordinal);
        string? profile = section.Value?["machineProfile"]?.GetValue<string>();
        bool declared = profile == nameof(LiveMachineProfile.ExchangeGuest) || profile == nameof(LiveMachineProfile.ExchangeTestAccount);
        Assert.True(named == declared, section.Key + ": testbed.json's exchangeVm and the section's machineProfile disagree about whether it is the Exchange VM");
        return named;
    }

    private static bool? GuestIsIndexed(string guest)
    {
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json");
        JsonArray assigned = JsonNode.Parse(File.ReadAllText(path))!["corpusIdConvention"]!["assigned"]!.AsArray();
        JsonNode? entry = assigned.SingleOrDefault(a => a?["guest"]?.GetValue<string>() == guest);
        return entry?["indexed"]?.GetValue<bool>();
    }

    // ------------------------------------------------------------------------ the good path

    [Fact]
    public void EveryTemplateValueIsTheTokenForItsOwnPath_AndNoNoteCarriesOne()
    {
        JsonObject template = JsonNode.Parse(TemplateText())!.AsObject();
        List<string> fields = new();
        foreach (KeyValuePair<string, JsonNode?> entry in template)
        {
            if (entry.Key.StartsWith('_'))
            {
                // A search for unreplaced tokens would find one in a note too, so the notes describe them in words.
                Assert.DoesNotContain("{{", entry.Value!.GetValue<string>(), StringComparison.Ordinal);
                continue;
            }

            if (entry.Value is JsonObject block)
            {
                foreach (KeyValuePair<string, JsonNode?> inner in block)
                {
                    string path = entry.Key + "." + inner.Key;
                    Assert.Equal("{{" + path + "}}", inner.Value!.GetValue<string>());
                    fields.Add(path);
                }

                continue;
            }

            Assert.Equal("{{" + entry.Key + "}}", entry.Value!.GetValue<string>());
            fields.Add(entry.Key);
        }

        Assert.Equal(TemplateFieldCount, fields.Count);
        Assert.Contains("hubPopulationManifestPath", fields);
        Assert.Contains("indexedStoreDisplayNames", fields);
        Assert.Contains("probeTerm", fields);
        Assert.Contains("subjectOnlyProbe.senderFragment", fields);
    }

    [Fact]
    public void TheTemplateRenderedWithSyntheticValues_LoadsThroughTheLiveTiersOwnLoader()
    {
        LiveTestSettings settings = Load(SyntheticValues());

        Assert.Equal(LiveMachineProfile.Portable, settings.MachineProfile);
        Assert.Equal(Hub, settings.TestHubStoreDisplayName);
        Assert.Equal(HubManifest, settings.HubPopulationManifestPath);
        Assert.Equal(new[] { Hub, CorpusStore, Bystander, Identity }, settings.ExpectedStoreDisplayNames);
        Assert.Equal(new[] { Hub, Bystander, CorpusStore }, settings.IndexedStoreDisplayNames);
        Assert.Equal(new[] { Hub, Bystander, CorpusStore }, settings.RequireIndexedStores());
        Assert.Empty(settings.ExpectedDelegateStoreDisplayNames);
        Assert.Equal(new[] { Bystander, CorpusStore }, settings.BystanderStoreDisplayNames);

        Assert.Equal("invoice", settings.ProbeTerm);
        Assert.NotNull(settings.SubjectOnlyProbe);
        Assert.True(settings.SubjectOnlyProbe!.IsComplete);
        Assert.Equal(Hub, settings.SubjectOnlyProbe.StoreDisplayName);
        Assert.Equal("Inbox/OutlookAI-Corpus-Folder-Notices", settings.SubjectOnlyProbe.FolderPath);

        Assert.NotNull(settings.Corpus);
        Assert.True(settings.Corpus!.IsComplete);
        Assert.Equal(CorpusStore, settings.Corpus.StoreDisplayName);
        Assert.Equal("vm-synthetic", settings.Corpus.CorpusId);
        Assert.Equal(4242, settings.Corpus.Seed);
        Assert.Equal("2026-08-01T00:00:00Z", settings.Corpus.AnchorUtc);
        Assert.Equal(1000, settings.Corpus.ItemCount);
        Assert.Equal(new[] { 7, 30, 60 }, settings.Corpus.WindowDays);

        Assert.NotNull(settings.MailSink);
        Assert.True(settings.MailSink!.IsComplete);
        Assert.Equal(2525, settings.MailSink.SubmitPort);
        Assert.Equal(1110, settings.MailSink.RetrievePort);
        Assert.Equal(1500, settings.MailSink.ConnectTimeoutMs);

        Assert.Contains("machineProfile=Portable", settings.Describe(), StringComparison.Ordinal);
        Assert.Contains("indexed=3", settings.Describe(), StringComparison.Ordinal);
    }

    [Fact]
    public void AndTheTierWouldAdmitIt_WithEveryDeclaredStorePolicedAndOnlyTheIdentityStoreWritable()
    {
        LiveTestSettings settings = Load(SyntheticValues());

        TripwireWatchReport report = Admit(settings);
        Assert.True(report.Usable);
        Assert.Equal(new[] { CorpusStore, Bystander }, report.Policed);
        Assert.Equal(new[] { Identity }, report.Writable);

        StoreWriteAllowlist allowlist = LiveStoreWriteGuard.Build(settings);
        foreach (StoreWriteKind kind in Enum.GetValues<StoreWriteKind>())
        {
            Assert.True(allowlist.IsAllowed(Hub, kind));
            Assert.False(allowlist.IsAllowed(CorpusStore, kind));
            Assert.False(allowlist.IsAllowed(Bystander, kind));
        }

        Assert.Equal(new[] { Identity }, allowlist.IdentityAccountsAmong(settings.ExpectedStoreDisplayNames));
    }

    [Fact]
    public void WithEveryOptionalBlockDeclaredAbsent_ItLeavesThemOut_AndStillLoadsAndIsAdmitted()
    {
        // A guest without an index, whose profile has no corpus and whose sink is not declared yet. The blocks are left
        // out and not written as null, which is the documented shape.
        JsonObject values = SyntheticValues();
        values["indexedStoreDisplayNames"] = new JsonArray();
        values["probeTerm"] = string.Empty;
        values["subjectOnlyProbe"] = null;
        values["corpus"] = null;
        values["mailSink"] = null;

        JsonObject rendered = JsonNode.Parse(Render(TemplateText(), values))!.AsObject();
        Assert.False(rendered.ContainsKey("subjectOnlyProbe"));
        Assert.False(rendered.ContainsKey("corpus"));
        Assert.False(rendered.ContainsKey("mailSink"));

        LiveTestSettings settings = LiveTestSettings.Parse(rendered.ToJsonString());
        Assert.Null(settings.SubjectOnlyProbe);
        Assert.Null(settings.Corpus);
        Assert.Null(settings.MailSink);
        Assert.Empty(settings.IndexedStores);
        Assert.True(Admit(settings).Usable);

        // An index test on it refuses instead of passing over an empty list.
        Assert.Throws<InvalidOperationException>(() => settings.RequireIndexedStores());
    }

    // -------------------------------------------------------------- the controls: it can fail

    [Fact]
    public void TheUnrenderedTemplateItself_IsRefusedByTheLoader()
    {
        // Copied to where the settings belong as it stands, the template has to stop the live tests.
        Assert.ThrowsAny<JsonException>(() => LiveTestSettings.Parse(TemplateText()));
    }

    [Theory]
    [MemberData(nameof(RefusedGroups))]
    public void WithNothingChanged_TheSettingsThatTheListStartsFromAreTaken(string group)
    {
        // Otherwise a refusal below could be about something else than the change.
        StartTheTier(StartOf(group).ToJsonString());
    }

    [Theory]
    [MemberData(nameof(RefusedNames))]
    public void SettingsOnTheListOfRefusedOnes_AreRefused_InTheWordsTheListGives(string what)
    {
        (_, JsonObject settings, string tier) = Refused().Single(r => r.What == what);
        Exception refusal = Assert.ThrowsAny<Exception>(() => StartTheTier(settings.ToJsonString()));
        Assert.Contains(tier, refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void EveryRefusalOfTheLoader_HasSettingsOnTheList()
    {
        // The renderer's self-test takes the same list. So a rule that the loader gains fails here until it has a line, and
        // that line fails there until the renderer knows the rule.
        string[] said = Refused()
            .Select(r => Record.Exception(() => StartTheTier(r.Settings.ToJsonString()))?.Message ?? string.Empty)
            .ToArray();
        string[][] refusals = SourceText.Members(SourceText.LiveSource("LiveTestSettings"))
            .Where(m => m.Name.StartsWith("Validate", StringComparison.Ordinal))
            .SelectMany(m => Refusal.Matches(m.Text))
            .Select(r => Words.Matches(r.Value).Select(w => Regex.Unescape(w.Groups["words"].Value)).ToArray())
            .ToArray();

        Assert.NotEmpty(refusals);
        Assert.Empty(refusals
            .Where(words => !said.Any(s => words.All(w => s.Contains(w, StringComparison.Ordinal))))
            .Select(words => string.Concat(words)));
    }

    [Fact]
    public void NoManifestOfTheHubsMail_IsAMachineWhoseHubHasNoGeneratedMail()
    {
        // The frontier test then says what it could not prove. A blank path is a mistake, and refused.
        JsonObject rendered = JsonNode.Parse(Render(TemplateText(), SyntheticValues()))!.AsObject();
        Assert.True(rendered.Remove("hubPopulationManifestPath"));
        LiveTestSettings settings = LiveTestSettings.Parse(rendered.ToJsonString());
        Assert.Null(settings.HubPopulationManifestPath);
        Assert.True(Admit(settings).Usable);
    }

    [Fact]
    public void EveryCommittedGuest_NamesItsOwnHubPopulationsManifest()
    {
        // Reset-HubPopulation.ps1 takes the population's id from the manifest's name, and the frontier test refuses a
        // hub that does not fit its manifest. So this has to be the guest's own, by the id that
        // corpusIdConvention.populations gives.
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json");
        JsonArray populations = JsonNode.Parse(File.ReadAllText(path))!["corpusIdConvention"]!["populations"]!["assigned"]!.AsArray();

        int guests = 0;
        foreach (KeyValuePair<string, JsonNode?> section in Guests())
        {
            if (section.Key.StartsWith('_') || IsTheExchangeVm(section))
            {
                continue;
            }

            guests++;
            JsonNode hub = Assert.Single(
                populations,
                p => p?["guest"]?.GetValue<string>() == section.Key && p?["population"]?.GetValue<string>() == "hub")!;
            string manifest = section.Value!["hubPopulationManifestPath"]!.GetValue<string>();
            Assert.Equal(@"C:\OutlookAI-Q5\corpus-" + hub["corpusId"]!.GetValue<string>() + ".jsonl", manifest);
            Assert.NotEqual(manifest, section.Value!["corpus"]?["manifestPath"]?.GetValue<string>());
        }

        Assert.Equal(2, guests);

        // And the documented example has the indexed guest's.
        JsonObject example = JsonNode.Parse(File.ReadAllText(ExampleLiveSettings.FilePath))!.AsObject();
        Assert.Equal(
            Guests()["OutlookAI-Indexed"]!["hubPopulationManifestPath"]!.GetValue<string>(),
            example["hubPopulationManifestPath"]!.GetValue<string>());
    }

    // ------------------------------------------------------------- the committed guest values

    [Fact]
    public void EveryFilledGuestSectionOfTestbedJson_RendersLoadsAndIsAdmitted()
    {
        // The renderer checks a guest's values by its own copy of the loader's rules. This takes them through the
        // loader itself. The renderer refuses a section that still has a placeholder, so here it is only named as
        // waiting.
        string template = TemplateText();
        List<string> guests = new();
        List<string> waiting = new();
        foreach (KeyValuePair<string, JsonNode?> section in Guests())
        {
            if (section.Key.StartsWith('_'))
            {
                continue;
            }

            guests.Add(section.Key);
            JsonObject values = Assert.IsType<JsonObject>(section.Value);
            if (HoldsPlaceholder(values))
            {
                waiting.Add(section.Key);
                continue;
            }

            LiveTestSettings settings = LiveTestSettings.Parse(Render(template, values));
            Assert.True(Admit(settings).Usable, section.Key + " renders to a file the tier would refuse.");
            _output.WriteLine(section.Key + ": rendered, loaded and admitted - " + settings.Describe() + ".");
        }

        Assert.NotEmpty(guests);
        if (waiting.Count > 0)
        {
            _output.WriteLine(
                "PROVED NOTHING about " + string.Join(", ", waiting) + ": still waiting on values only the "
                + "guest can supply, so the renderer refuses them and there is nothing to load yet.");
        }
    }

    [Fact]
    public void TheCommittedProbeValues_AreTheGeneratorsOwn_OnTheIndexedGuestAndAbsentOnTheOther()
    {
        // A probe term that is not in the hub's generated mail would fail six index tests, far from the cause. So the
        // committed values are held to what the generator puts there.
        CorpusSubjectOnlyProbe generated = new CorpusPlan(
            new CorpusPlanOptions("hub-check", 1, new DateTime(2026, 9, 24, 0, 0, 0, DateTimeKind.Utc))
            {
                Population = CorpusPopulationKind.Hub,
                Owner = CorpusMailboxOwner.ForStore(Hub),
            }).Population!.SubjectOnlyProbe!;

        int indexedGuests = 0;
        foreach (KeyValuePair<string, JsonNode?> section in Guests())
        {
            if (section.Key.StartsWith('_'))
            {
                continue;
            }

            JsonObject values = section.Value!.AsObject();
            if (IsTheExchangeVm(section))
            {
                // A real mailbox without generated mail. A probe would have to be read out of its owner's mail, so it
                // has none.
                Assert.Equal(string.Empty, values["probeTerm"]!.GetValue<string>());
                Assert.Null(values["subjectOnlyProbe"]);
                Assert.Null(values["hubPopulationManifestPath"]);
                continue;
            }

            bool? indexed = GuestIsIndexed(section.Key);
            Assert.True(indexed != null, section.Key + " has no corpusIdConvention entry saying whether it is indexed.");
            if (indexed == true)
            {
                indexedGuests++;
                Assert.Equal(CorpusPopulation.ProbeTerm, values["probeTerm"]!.GetValue<string>());
                JsonObject probe = values["subjectOnlyProbe"]!.AsObject();
                Assert.Equal(generated.FolderPath, probe["folderPath"]!.GetValue<string>());
                Assert.Equal(generated.SubjectTerm, probe["subjectTerm"]!.GetValue<string>());
                Assert.Equal(generated.SenderFragment, probe["senderFragment"]!.GetValue<string>());
            }
            else
            {
                Assert.Empty(values["indexedStoreDisplayNames"]!.AsArray());
                Assert.Equal(string.Empty, values["probeTerm"]!.GetValue<string>());
                Assert.Null(values["subjectOnlyProbe"]);
            }
        }

        Assert.Equal(1, indexedGuests);

        // And the documented example has the same values.
        JsonObject example = JsonNode.Parse(File.ReadAllText(ExampleLiveSettings.FilePath))!.AsObject();
        Assert.Equal(CorpusPopulation.ProbeTerm, example["probeTerm"]!.GetValue<string>());
        Assert.Equal(generated.FolderPath, example["subjectOnlyProbe"]!["folderPath"]!.GetValue<string>());
        Assert.Equal(generated.SubjectTerm, example["subjectOnlyProbe"]!["subjectTerm"]!.GetValue<string>());
        Assert.Equal(generated.SenderFragment, example["subjectOnlyProbe"]!["senderFragment"]!.GetValue<string>());
    }

    [Fact]
    public void TheIndexedGuestsCorpus_DeclaresOnlyThe30And60DayWindows_AndStaysFreshUntilTheDateItsNoteGives()
    {
        // The indexed guest's corpus has no window of 7 days. No live test asks for one, and with it
        // LiveCorpusFreshness would refuse every live test from a week after the corpus's newest mail. This is the
        // check that a run makes at its start, on the committed seed, anchor and count.
        JsonObject corpus = Guests()["OutlookAI-Indexed"]!["corpus"]!.AsObject();
        int[] windows = corpus["windowDays"]!.AsArray().Select(n => n!.GetValue<int>()).ToArray();
        Assert.Equal(new[] { 30, 60 }, windows);

        DateTime anchor = CorpusManifest.ParseUtc(corpus["anchorUtc"]!.GetValue<string>())
            ?? throw new InvalidOperationException("the indexed guest's corpus anchor is not an instant");
        var plan = new CorpusPlan(new CorpusPlanOptions(
            corpus["corpusId"]!.GetValue<string>(), corpus["seed"]!.GetValue<long>(), anchor));
        int count = corpus["itemCount"]!.GetValue<int>();

        // The newest mail is of 2026-10-02T23:59:16Z, so it is inside 30 days until the end of 2026-11-01.
        var lastFreshMinute = new DateTime(2026, 11, 1, 23, 59, 0, DateTimeKind.Utc);
        Assert.Equal(
            CorpusFreshnessVerdict.Fresh,
            CorpusFreshness.Evaluate(plan, count, TimeSpan.Zero, lastFreshMinute, windows).Verdict);

        // A day later the 30-day window is empty, and a run is refused.
        CorpusFreshnessReport expired = CorpusFreshness.Evaluate(
            plan, count, TimeSpan.Zero, new DateTime(2026, 11, 2, 0, 0, 0, DateTimeKind.Utc), windows);
        Assert.Equal(CorpusFreshnessVerdict.WindowsEmptied, expired.Verdict);
        Assert.Equal(new[] { 30 }, expired.EmptiedWindowDays);

        // With the example's windows it would be refused from a week after the newest mail.
        int[] exampleWindows = JsonNode.Parse(File.ReadAllText(ExampleLiveSettings.FilePath))!
            ["corpus"]!["windowDays"]!.AsArray().Select(n => n!.GetValue<int>()).ToArray();
        Assert.Contains(7, exampleWindows);
        Assert.Equal(
            CorpusFreshnessVerdict.WindowsEmptied,
            CorpusFreshness.Evaluate(plan, count, TimeSpan.Zero, new DateTime(2026, 10, 10, 0, 0, 0, DateTimeKind.Utc), exampleWindows).Verdict);
    }
}
