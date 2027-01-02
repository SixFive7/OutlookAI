// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The made-up mailboxes (populations) that the corpus tool builds in a test guest's hub, bystander and identity
/// stores, held against the live tests that read those stores.
/// <para>
/// Those tests ask something exact of their store: fewer than 100 hits in a search of the hub, a word that is in
/// every subject of one folder and in no body, a conversation that holds the newest mail, an attachment of each kind.
/// A mailbox that misses one is built all the same, and then a live test fails on it, or passes and proves nothing.
/// So each demand is checked here on the plan, and where it can be by the live test's own rule:
/// <see cref="HubCorpus.RankedCleanTerms"/> runs on a walk made from the plan.
/// </para>
/// <para>
/// What Outlook does with the writes is not covered.
/// </para>
/// </summary>
public sealed class CorpusPopulationTests
{
    private static readonly DateTime Anchor = new(2026, 9, 24, 9, 0, 0, DateTimeKind.Utc);

    private const string HubStore = "tier@vm.invalid";
    private const string BystanderStore = "bystander@vm.invalid";
    private const string IdentityStore = "identity@vm.invalid";

    /// <summary>
    /// The live test Search_TopOne_OnHubStore wants 2 to 99 hits in the hub. This leaves room for the drafts that
    /// other tests keep there during a run.
    /// </summary>
    private const int HubSearchRowCeiling = 80;

    /// <param name="undated">
    /// Adds all three undated kinds without a planned date (<see cref="CorpusPlanOptions.IncludeUndatedItems"/>). No
    /// switch of the command line asks for them: only these tests do.
    /// </param>
    /// <param name="contacts">
    /// The indexed guest's undated CONTACTS (Q98 (f), <see cref="CorpusPlanOptions.IncludeUndatedContacts"/>).
    /// </param>
    private static CorpusPlan Plan(CorpusPopulationKind kind, string store, long seed = 8181, string? id = null, bool undated = false, bool contacts = false, bool allKinds = false)
        => new(new CorpusPlanOptions(id ?? kind.ToString().ToLowerInvariant() + "-synthetic", seed, Anchor)
        {
            Population = kind,
            Owner = CorpusMailboxOwner.ForStore(store),
            IncludeUndatedItems = undated,
            IncludeUndatedContacts = contacts,
            IncludeAllKinds = allKinds,
        });

    private static CorpusPlan AllKindsHub() => Plan(CorpusPopulationKind.Hub, HubStore, allKinds: true);

    private static CorpusPlan AllKindsBystander() => Plan(CorpusPopulationKind.Bystander, BystanderStore, 8282, allKinds: true);

    private static CorpusPlan Hub(bool undated = false) => Plan(CorpusPopulationKind.Hub, HubStore, undated: undated);

    private static CorpusPlan Bystander(bool undated = false) => Plan(CorpusPopulationKind.Bystander, BystanderStore, 8282, undated: undated);

    private static CorpusPlan Identity() => Plan(CorpusPopulationKind.Identity, IdentityStore, 8383);

    private static IEnumerable<int> Ordinals(CorpusPlan plan) => Enumerable.Range(1, plan.FixedItemCount!.Value);

    private static string Body(CorpusPlan plan, int ordinal) => plan.BuildBody(plan.Describe(ordinal));

    /// <summary>
    /// What <c>OutlookComSession.WalkStoreMailItems</c> would return for the built store: the mail (OlObjectClass
    /// 43), and none of the appointments, contacts and tasks.
    /// </summary>
    private static List<ComWalkedItem> MailWalk(CorpusPlan plan)
        => Ordinals(plan)
            .Where(o => plan.Describe(o).Kind is CorpusItemKind.Mail)
            .Select(o =>
            {
                CorpusItemSpec spec = plan.Describe(o);
                return new ComWalkedItem(
                    "E" + o.ToString("D8", CultureInfo.InvariantCulture),
                    spec.Subject,
                    Body(plan, o),
                    spec.IsUndated ? null : spec.ReceivedUtc,
                    plan.FolderLabel(spec.FolderId),
                    43);
            }).ToList();

    /// <summary>
    /// What the completeness oracle and <c>LivePhase3Fixture.TestHubCorpus</c> take their terms from: the mail of the
    /// walk that has a ReceivedTime, which is all of it.
    /// </summary>
    private static List<ComWalkedItem> Walk(CorpusPlan plan)
        => MailWalk(plan).Where(i => i.ReceivedTime.HasValue).ToList();

    /// <summary>The ordinals of the dated items - everything <see cref="CorpusPlan.Enrich"/> answers for.</summary>
    private static IEnumerable<int> Dated(CorpusPlan plan) => Ordinals(plan).Where(o => !plan.Describe(o).IsUndated);

    /// <summary>The ordinals of the undated items.</summary>
    private static IEnumerable<int> Undated(CorpusPlan plan) => Ordinals(plan).Where(o => plan.Describe(o).IsUndated);

    private static IEnumerable<string> Tokens(string text, int min = 4, int max = int.MaxValue)
        => Regex.Matches(text, "[A-Za-z]+", RegexOptions.CultureInvariant)
            .Select(m => m.Value.ToLowerInvariant())
            .Where(t => t.Length >= min && t.Length <= max);

    // ================================================================ the measurement corpus has no population

    [Fact]
    public void TheMeasurementCorpusShapeKey_IsExactlyTheOneTestbedJsonRecords()
    {
        // The measurement corpus is made again from the values in testbed.json. With another key the tool refuses the
        // manifest of a corpus that is already built.
        string path = Path.Combine(RepoPaths.RepoRoot(), "Testbed", "testbed.json");
        JsonObject corpus = JsonNode.Parse(File.ReadAllText(path))!["corpus"]!.AsObject();
        var options = new CorpusPlanOptions(
            corpus["corpusId"]!.GetValue<string>(),
            corpus["seed"]!.GetValue<long>(),
            CorpusOptions.ParseAnchor(corpus["anchor"]!.GetValue<string>()));

        Assert.Null(options.Population);
        Assert.Equal(corpus["shapeKey"]!.GetValue<string>(), options.ShapeKey);
        Assert.Null(new CorpusPlan(options).Population);
        Assert.Null(new CorpusPlan(options).Enrich(1));
        Assert.Null(new CorpusPlan(options).FixedItemCount);
    }

    [Fact]
    public void APopulationShapeKey_IsTheCorpusKeyPlusItsKindVersionAndOwner()
    {
        CorpusPlan hub = Hub();
        var bare = new CorpusPlanOptions(hub.Options.CorpusId, hub.Options.Seed, Anchor);

        Assert.StartsWith(bare.ShapeKey, hub.Options.ShapeKey, StringComparison.Ordinal);
        Assert.EndsWith("|p:hub:v" + CorpusPopulation.Version + "|o:" + HubStore + "<" + HubStore + ">", hub.Options.ShapeKey, StringComparison.Ordinal);
        Assert.NotEqual(Plan(CorpusPopulationKind.Bystander, HubStore).Options.ShapeKey, hub.Options.ShapeKey);
        Assert.NotEqual(Plan(CorpusPopulationKind.Hub, "other@vm.invalid").Options.ShapeKey, hub.Options.ShapeKey);
    }

    // ================================================================ determinism

    [Fact]
    public void APopulation_IsAPureFunctionOfItsParameters()
    {
        CorpusPlan a = Hub();
        CorpusPlan b = Hub();
        foreach (int o in Ordinals(a))
        {
            Assert.Equal(a.Describe(o), b.Describe(o));
            Assert.Equal(Body(a, o), Body(b, o));
            Assert.Equal(a.Enrich(o), b.Enrich(o));
        }

        CorpusPlan reseeded = Plan(CorpusPopulationKind.Hub, HubStore, seed: 9999);
        Assert.NotEqual(Render(a), Render(reseeded));
    }

    [Fact]
    public void TheHubPopulation_ContentDigestIsPinned()
    {
        // Everything that a rebuild from the same seed gives: subjects, bodies, dates, folders, read state, senders,
        // recipients, attachments and conversation indexes. A change here needs a new CorpusPopulation.Version, so
        // that an old manifest is refused and not continued.
        Assert.Equal(PinnedHubDigest, Sha256(Render(Hub())));
    }

    /// <summary>The hub as it is built, population version 2: its fifty-six dated items, ordinals 1 to 56.</summary>
    private const string PinnedHubDigest = "F53EEF8213C6B98AE1BD8DE5F649AC3854C9DE7BE0E4102FDC98D30911771F9D";

    [Fact]
    public void TheHubPopulationWithItsUndatedItems_IsStillVersionTwo_Unchanged()
    {
        // The hub with all three undated kinds. The all-kinds population has the same items at the same ordinals, and
        // there an appointment and a task get a date as well.
        Assert.Equal(PinnedHubDigestWithUndatedItems, Sha256(Render(Hub(undated: true))));
    }

    /// <summary>
    /// The dated items of <see cref="PinnedHubDigest"/>, then four appointments, four contacts and four tasks,
    /// ordinals 57 to 68.
    /// </summary>
    private const string PinnedHubDigestWithUndatedItems = "A791C745CBF20C5505001E086E20003AB518790354D693F21E486FE670874D24";

    [Fact]
    public void ByDefault_NoPopulationCarriesAnUndatedItem_AndEachIsAPrefixOfTheOneThatDoes()
    {
        // Off by default: in a data file Outlook gives an item of each of these kinds a delivery time and refuses to
        // remove it.
        Assert.False(new CorpusPlanOptions("x", 1, Anchor).IncludeUndatedItems);

        foreach ((CorpusPlan built, CorpusPlan full, int dated, int undated) in new[]
        {
            (Hub(), Hub(undated: true), 56, 12),
            (Bystander(), Bystander(undated: true), 300, 42),
            (Identity(), Plan(CorpusPopulationKind.Identity, IdentityStore, 8383, undated: true), 8, 0),
        })
        {
            string kind = built.Population!.Kind.ToString();
            Assert.Equal(dated, built.FixedItemCount);
            Assert.Equal(dated + undated, full.FixedItemCount);
            Assert.Empty(Undated(built));
            Assert.Empty(built.Population.UndatedKinds);
            Assert.Empty(built.Population.UndatedFolderIds);
            Assert.Equal(undated, Undated(full).Count());

            // The undated items come last and every item before them is the same. So the switch is not in the shape
            // key, and a tool with the switch on can tear down a population that was built without them.
            Assert.Equal(full.Options.ShapeKey, built.Options.ShapeKey);
            Assert.Equal(Enumerable.Range(1, dated), Dated(full));
            foreach (int o in Ordinals(built))
            {
                Assert.True(full.Describe(o) == built.Describe(o), $"{kind} ordinal {o} differs");
                Assert.Equal(Body(full, o), Body(built, o));
                Assert.Equal(full.Enrich(o), built.Enrich(o));
            }
        }

        // The control: with no undated kind there is nothing to probe, and the build is not refused for it.
        (bool proceed, string message) = CorpusUndatedFidelity.Decide(Hub().Population!.UndatedKinds, Array.Empty<CorpusUndatedProbe>());
        Assert.True(proceed, message);
        Assert.Contains("carries no undated item", message, StringComparison.Ordinal);

        // No switch of the command line turns them on: what the tool plans here is a hub of 56 and a bystander of
        // 300.
        foreach ((string population, string store, int items) in new[] { ("hub", HubStore, 56), ("bystander", BystanderStore, 300), ("identity", IdentityStore, 8) })
        {
            CorpusOptions cli = CorpusOptions.Parse(new[] { "--population", population, "--store", store, "--corpus-id", population + "-x", "--seed", "1", "--anchor", "2026-10-03T08:00:00Z" });
            Assert.False(cli.ToPlanOptions().IncludeUndatedItems);
            Assert.Equal(items, new CorpusPlan(cli.ToPlanOptions()).FixedItemCount);
        }
    }

    [Fact]
    public void TheDatedHubItems_AreExactlyVersionOnes()
    {
        // The digest of version 1, which had no undated items, over the fields it rendered: the dated items are the
        // same in both versions.
        CorpusPlan hub = Hub();
        var sb = new StringBuilder();
        foreach (int o in Dated(hub))
        {
            CorpusItemSpec s = hub.Describe(o);
            sb.Append(o).Append('|').Append(s.FolderId).Append('|').Append(s.Subject).Append('|')
                .Append(CorpusManifest.FormatUtc(s.ReceivedUtc)).Append('|').Append(CorpusManifest.FormatUtc(s.SentUtc))
                .Append('|').Append(s.IsRead).Append('|').Append(Body(hub, o)).Append('|')
                .Append(hub.Enrich(o)!.Render()).Append('\n');
        }

        Assert.Equal(Enumerable.Range(1, 56), Dated(hub));
        Assert.Equal("D9B4032E9EF1C84264834E29C52E23921E9F1EB33548F057655D5ED70A972EC0", Sha256(sb.ToString()));
    }

    // ================================================================ the indexed guest's undated contacts (Q98 (f))

    [Fact]
    public void TheIndexedGuestsContacts_AreTheSameUndatedRowCounts_EveryOneAContact_AfterUnchangedDatedItems()
    {
        // Measured on the indexed guest 2026-10-03: an appointment and a task saved into a PST are indexed with
        // a received date (their creation time); a contact is not. So the indexed guest's hub and bystander carry
        // CONTACTS alone - as many as version 2 sized its undated rows for: twelve, and forty-two.
        foreach ((CorpusPlan built, CorpusPlan withContacts, int dated, int contacts) in new[]
        {
            (Hub(), Plan(CorpusPopulationKind.Hub, HubStore, contacts: true), 56, 12),
            (Bystander(), Plan(CorpusPopulationKind.Bystander, BystanderStore, 8282, contacts: true), 300, 42),
        })
        {
            string kind = built.Population!.Kind.ToString();
            Assert.Equal(dated + contacts, withContacts.FixedItemCount);
            Assert.Equal(Enumerable.Range(dated + 1, contacts), Undated(withContacts));
            Assert.All(Undated(withContacts), o => Assert.Equal(CorpusItemKind.Contact, withContacts.Describe(o).Kind));
            Assert.Equal(new[] { CorpusItemKind.Contact }, withContacts.Population!.UndatedKinds);
            Assert.Equal(new[] { CorpusItemKinds.ContactsFolderId }, withContacts.Population.UndatedFolderIds);
            Assert.Equal(CorpusUndatedCriterion.IndexHoldsNoDate, withContacts.Population.UndatedCriterion);
            Assert.Equal(CorpusUndatedCriterion.None, built.Population.UndatedCriterion);

            // Every dated item is the one the default builds - the contacts only come after them.
            foreach (int o in Ordinals(built))
            {
                Assert.True(withContacts.Describe(o) == built.Describe(o), $"{kind} ordinal {o} differs");
                Assert.Equal(Body(withContacts, o), Body(built, o));
                Assert.Equal(withContacts.Enrich(o), built.Enrich(o));
            }

            // Each contact is tagged, parses back to its ordinal, and carries the undated vocabulary only; its name
            // carries the subject (the undated probe proves the tag survives on the store before a contact is built).
            foreach (int o in Undated(withContacts))
            {
                CorpusItemSpec spec = withContacts.Describe(o);
                Assert.True(CorpusPlan.TryParseOrdinal(spec.Subject, withContacts.Options.CorpusId, out int parsed));
                Assert.Equal(o, parsed);
                Assert.Equal(spec.Subject, withContacts.UndatedDetail(o)!.ContactFullName);
                Assert.Null(withContacts.Enrich(o));
            }

            // IN THE SHAPE KEY, unlike version 2's switch: the contacts take the ordinals where the full undated set
            // puts appointments, so no tool may continue one as the other.
            Assert.Equal(built.Options.ShapeKey + CorpusPlanOptions.UndatedContactsShapeKeyMarker, withContacts.Options.ShapeKey);
            Assert.True(CorpusPlanOptions.ShapeKeyCarriesUndatedContacts(withContacts.Options.ShapeKey));
            Assert.False(CorpusPlanOptions.ShapeKeyCarriesUndatedContacts(built.Options.ShapeKey));
            CorpusPlan full = built.Population.Kind == CorpusPopulationKind.Hub ? Hub(undated: true) : Bystander(undated: true);
            Assert.Equal(withContacts.FixedItemCount, full.FixedItemCount);
            Assert.NotEqual(full.Options.ShapeKey, withContacts.Options.ShapeKey);
            Assert.Equal(CorpusItemKind.Appointment, full.Describe(dated + 1).Kind);
            Assert.Equal(CorpusItemKind.Contact, withContacts.Describe(dated + 1).Kind);
            Assert.Equal(CorpusUndatedCriterion.StoreHoldsNoDate, full.Population!.UndatedCriterion);
        }
    }

    [Fact]
    public void TheContactsHub_ContentDigestIsPinned()
    {
        // The indexed guest's hub (Q98 (f)): the fifty-six dated items of PinnedHubDigest, then twelve contacts.
        Assert.Equal(PinnedHubDigestWithUndatedContacts, Sha256(Render(Plan(CorpusPopulationKind.Hub, HubStore, contacts: true))));
    }

    /// <summary>
    /// Recorded 2026-10-03 from population format version 2 with <see cref="CorpusPlanOptions.IncludeUndatedContacts"/>:
    /// ordinals 1-56 as <see cref="PinnedHubDigest"/>, then twelve undated contacts, 57-68.
    /// </summary>
    private const string PinnedHubDigestWithUndatedContacts = "26D9CD681651D582ACEFE8BDDDA4C40842093F7C6B9A91099EEE49A83EEB8CE1";

    [Fact]
    public void TheContactsOption_IsRefusedWhereItDescribesNothing_OrBesideTheFullUndatedSet()
    {
        // The identity population carries no undated item, and the two switches put different kinds at the same ordinals.
        ArgumentException identity = Assert.Throws<ArgumentException>(
            () => Plan(CorpusPopulationKind.Identity, IdentityStore, 8383, contacts: true));
        Assert.Contains("identity", identity.Message, StringComparison.OrdinalIgnoreCase);
        ArgumentException both = Assert.Throws<ArgumentException>(
            () => Plan(CorpusPopulationKind.Hub, HubStore, undated: true, contacts: true));
        Assert.Contains("not both", both.Message, StringComparison.Ordinal);

        // The command line: --undated-contacts reaches the plan, and needs a population.
        CorpusOptions hub = CorpusOptions.Parse(new[] { "--population", "hub", "--store", HubStore, "--corpus-id", "hub-x", "--seed", "1", "--anchor", "2026-10-03T08:00:00Z", "--undated-contacts" });
        Assert.True(hub.UndatedContacts);
        Assert.True(hub.ToPlanOptions().IncludeUndatedContacts);
        Assert.False(hub.ToPlanOptions().IncludeUndatedItems);
        Assert.Equal(68, new CorpusPlan(hub.ToPlanOptions()).FixedItemCount);
        CorpusOptions bystander = CorpusOptions.Parse(new[] { "--population", "bystander", "--store", BystanderStore, "--corpus-id", "bystander-x", "--seed", "1", "--anchor", "2026-10-03T08:00:00Z", "--undated-contacts" });
        Assert.Equal(342, new CorpusPlan(bystander.ToPlanOptions()).FixedItemCount);
        Assert.False(CorpusOptions.Parse(new[] { "--population", "hub", "--store", HubStore, "--corpus-id", "hub-x", "--seed", "1", "--anchor", "2026-10-03T08:00:00Z" }).ToPlanOptions().IncludeUndatedContacts);
        CorpusOptions corpus = CorpusOptions.Parse(new[] { "--corpus-id", "vm-x", "--seed", "1", "--anchor", "2026-10-03", "--undated-contacts" });
        Assert.Contains("--population", Assert.Throws<ArgumentException>(() => corpus.ToPlanOptions()).Message, StringComparison.Ordinal);
        CorpusOptions identityCli = CorpusOptions.Parse(new[] { "--population", "identity", "--store", IdentityStore, "--corpus-id", "identity-x", "--seed", "1", "--anchor", "2026-10-03T08:00:00Z", "--undated-contacts" });
        Assert.Throws<ArgumentException>(() => new CorpusPlan(identityCli.ToPlanOptions()));
    }

    [Fact]
    public void TheContactsProbe_AcceptsADeliveryTimeInTheStore_AndRefusesEverythingElseAsBefore()
    {
        // What the guest measured for a contact saved into a PST: in its folder, tagged, its class - and DATED in
        // the store (the PropertyAccessor and the folder's table agree). With nothing trying to remove the date,
        // no removal is refused either.
        IReadOnlyList<CorpusItemKind> kinds = new[] { CorpusItemKind.Contact };
        var measured = new CorpusUndatedProbe(CorpusItemKind.Contact, true, true, true, HasNoDeliveryTime: false, true, true, null, null, StoreTableSaysUndated: false);

        (bool proceed, string message) = CorpusUndatedFidelity.Decide(kinds, new[] { measured }, CorpusUndatedCriterion.IndexHoldsNoDate);
        Assert.True(proceed, message);
        Assert.Contains("UNDATED is the index", message, StringComparison.Ordinal);
        Assert.Contains("corpus-indexed", message, StringComparison.Ordinal);

        // The control: the same probe judged as version 2's full set - undated in the STORE - is refused, as it was.
        (bool storeCriterion, string storeWhy) = CorpusUndatedFidelity.Decide(kinds, new[] { measured });
        Assert.False(storeCriterion);
        Assert.Contains("CARRIES a delivery time", storeWhy, StringComparison.Ordinal);
        Assert.False(CorpusUndatedFidelity.Decide(kinds, new[] { measured }, CorpusUndatedCriterion.StoreHoldsNoDate).Proceed);

        // Everything else still refuses a contact: a lost tag, a save outside the target, the wrong folder or class.
        foreach (Func<CorpusUndatedProbe, CorpusUndatedProbe> spoil in new Func<CorpusUndatedProbe, CorpusUndatedProbe>[]
        {
            p => p with { FolderReachable = false },
            p => p with { InTheFolder = false },
            p => p with { SubjectTagParses = false },
            p => p with { ClassMatches = false },
            p => p with { InTheTargetStore = false },
            p => p with { Error = "boom" },
        })
        {
            (bool refused, string why) = CorpusUndatedFidelity.Decide(kinds, new[] { spoil(measured) }, CorpusUndatedCriterion.IndexHoldsNoDate);
            Assert.False(refused);
            Assert.Contains("CONTACT", why, StringComparison.Ordinal);
        }

        Assert.False(CorpusUndatedFidelity.Decide(kinds, Array.Empty<CorpusUndatedProbe>(), CorpusUndatedCriterion.IndexHoldsNoDate).Proceed);
    }

    [Fact]
    public void TheContactsReadBack_CountsTheStoresDeliveryTime_WithoutFailingOnIt_AndStillCatchesTheWrongKind()
    {
        CorpusPlan hub = Plan(CorpusPopulationKind.Hub, HubStore, contacts: true);
        int count = hub.FixedItemCount!.Value;

        // As a PST gives them: every contact WITH a delivery time Outlook will not remove.
        List<CorpusEnrichmentObservation> seen = PerfectReadBack(hub)
            .Select(o => hub.Describe(o.Ordinal).IsUndated ? o with { HasDeliveryTime = true } : o).ToList();
        CorpusEnrichmentReport report = CorpusEnrichmentCheck.Compare(hub, count, seen);
        Assert.Equal(12, report.UndatedPlanned);
        Assert.Equal(0, report.UndatedCarryingADate);
        Assert.Equal(12, report.UndatedDatedInTheStore);
        Assert.Equal(CorpusUndatedCriterion.IndexHoldsNoDate, report.UndatedCriterion);
        (bool clean, string message) = CorpusEnrichmentCheck.Decide(report);
        Assert.True(clean, message);
        Assert.Contains("12 of them UNDATED IN THE INDEX", message, StringComparison.Ordinal);

        // The same observations under version 2's full set would be twelve faults - the control.
        CorpusPlan full = Hub(undated: true);
        List<CorpusEnrichmentObservation> fullSeen = PerfectReadBack(full)
            .Select(o => full.Describe(o.Ordinal).IsUndated ? o with { HasDeliveryTime = true } : o).ToList();
        Assert.Equal(12, CorpusEnrichmentCheck.Compare(full, full.FixedItemCount!.Value, fullSeen).UndatedCarryingADate);

        // And a contact that reads back as another kind is still a fault.
        int contact = Undated(hub).First();
        seen[contact - 1] = seen[contact - 1] with { MessageClass = "IPM.Note" };
        (bool wrongKind, string why) = CorpusEnrichmentCheck.Decide(CorpusEnrichmentCheck.Compare(hub, count, seen));
        Assert.False(wrongKind);
        Assert.Contains("message class", why, StringComparison.Ordinal);
    }

    [Fact]
    public void TheContactsIndexCoverage_SaysHowManyContactsTheIndexHoldsUndated()
    {
        CorpusPlan hub = Plan(CorpusPopulationKind.Hub, HubStore, contacts: true);
        int count = hub.FixedItemCount!.Value;
        CorpusIndexCoverageReport all = CorpusIndexCoverage.Compare(hub, count, PerfectIndex(hub), null);
        (bool complete, string message) = CorpusIndexCoverage.Decide(all);
        Assert.True(complete, message);
        Assert.Equal(12, all.UndatedPlanned);
        Assert.Equal(12, all.UndatedIndexed);
        Assert.Equal(0, all.UndatedIndexedWithADate);
        Assert.Contains("(12 of them undated; 12 of those in the index, 12 with no received date)", message, StringComparison.Ordinal);
        Assert.Equal(Anchor.AddMinutes(-1), all.NewestIndexedUtc);

        // A contact the index DID date is counted out of the undated rows, and said so.
        List<CorpusIndexedRow> rows = PerfectIndex(hub);
        int contact = Undated(hub).First();
        rows[contact - 1] = rows[contact - 1] with { DateReceivedUtc = Anchor };
        (bool stillComplete, string dated) = CorpusIndexCoverage.Decide(CorpusIndexCoverage.Compare(hub, count, rows, null));
        Assert.True(stillComplete, dated);
        Assert.Contains("12 of those in the index, 11 with no received date", dated, StringComparison.Ordinal);
        Assert.Contains("UNDATED item(s) a received date anyway", dated, StringComparison.Ordinal);

        // And a population with no undated row keeps the line it always printed.
        CorpusPlan built = Hub();
        (_, string plain) = CorpusIndexCoverage.Decide(CorpusIndexCoverage.Compare(built, 56, PerfectIndex(built), null));
        Assert.Contains("(0 of them undated)", plain, StringComparison.Ordinal);
    }

    [Fact]
    public void ThePlanSheet_SaysTheContactsAreDatedInTheStoreAndUndatedInTheIndex()
    {
        CorpusOptions cli = CorpusOptions.Parse(new[] { "--population", "hub", "--store", HubStore, "--corpus-id", "hub-x", "--seed", "8181", "--anchor", "2026-10-03T08:00:00Z", "--undated-contacts" });
        using var output = new StringWriter(CultureInfo.InvariantCulture);
        Assert.Equal(0, CorpusCommands.RunPlan(cli, output));
        string sheet = output.ToString();
        Assert.Contains("  items                 : 68", sheet, StringComparison.Ordinal);
        Assert.Contains("undated items         : contact=12 - dated in the store, UNDATED in the index (Q98 (f))", sheet, StringComparison.Ordinal);
        Assert.Contains("  undated               : 12", sheet, StringComparison.Ordinal);
    }

    // ================================================================ all three kinds, dated as the index needs it

    [Fact]
    public void TheAllKindsPopulation_IsVersion2sFullSet_AtItsOrdinals_AndOnlyTheAppointmentsAndTasksGainADate()
    {
        // The full undated set at its own ordinals: four of each kind in the hub, fourteen in the bystander. Only an
        // appointment and a task differ, by a planned delivery time. In a data file the Windows index gives those two
        // the time of their creation as received date, and gives a contact none (measured on the indexed guest).
        foreach ((CorpusPlan built, CorpusPlan full, CorpusPlan allKinds, int dated, int perKind) in new[]
        {
            (Hub(), Hub(undated: true), AllKindsHub(), 56, 4),
            (Bystander(), Bystander(undated: true), AllKindsBystander(), 300, 14),
        })
        {
            string kind = built.Population!.Kind.ToString();
            Assert.Equal(dated + (3 * perKind), allKinds.FixedItemCount);
            Assert.Equal(full.FixedItemCount, allKinds.FixedItemCount);
            Assert.Equal(CorpusItemKinds.Undated, allKinds.Population!.UndatedKinds);
            Assert.Equal(CorpusUndatedCriterion.IndexDatesAsPlanned, allKinds.Population.UndatedCriterion);
            Assert.Equal(Enumerable.Range(dated + 1, 3 * perKind), Undated(allKinds));

            foreach (int o in Ordinals(allKinds))
            {
                Assert.True(allKinds.Describe(o) == full.Describe(o), $"{kind} ordinal {o} differs from the full set");
                Assert.Equal(Body(full, o), Body(allKinds, o));
                Assert.Equal(full.Enrich(o), allKinds.Enrich(o));
                CorpusUndatedDetail? want = full.UndatedDetail(o);
                CorpusUndatedDetail? got = allKinds.UndatedDetail(o);
                Assert.Equal(want == null, got == null);
                if (want != null)
                {
                    // The same appointment at the same hour, the same contact under the same name: only the date is
                    // added.
                    Assert.Equal(want, got! with { DeliveryUtc = null });
                    Assert.Null(want.DeliveryUtc);
                    bool dates = got.Kind is CorpusItemKind.Appointment or CorpusItemKind.Task;
                    Assert.Equal(dates, got.DeliveryUtc != null);
                    Assert.Equal(got.DeliveryUtc, allKinds.Population.PlannedDeliveryUtc(o));
                }
                else
                {
                    Assert.Null(allKinds.Population.PlannedDeliveryUtc(o));
                }
            }

            // The dated items are those of the default, so the hub's newest mail is the same.
            Assert.Equal(
                built.Report(1, built.FixedItemCount!.Value).NewestReceivedUtc,
                allKinds.Report(1, allKinds.FixedItemCount!.Value).NewestReceivedUtc);

            // In the shape key, because the appointments and tasks have a date that the full undated set does not
            // give them.
            Assert.Equal(built.Options.ShapeKey + CorpusPlanOptions.AllKindsShapeKeyMarker, allKinds.Options.ShapeKey);
            Assert.True(CorpusPlanOptions.ShapeKeyCarriesAllKinds(allKinds.Options.ShapeKey));
            Assert.False(CorpusPlanOptions.ShapeKeyCarriesUndatedContacts(allKinds.Options.ShapeKey));
            Assert.False(CorpusPlanOptions.ShapeKeyCarriesAllKinds(full.Options.ShapeKey));
            Assert.NotEqual(full.Options.ShapeKey, allKinds.Options.ShapeKey);
        }
    }

    [Fact]
    public void TheAllKindsDates_AreOlderThanEveryDatedItem_DistinctAndFixedByTheAnchor()
    {
        // One day older than the oldest dated item the population can hold, and one hour more per ordinal. So with
        // the newest first every appointment and task sorts after all the mail, is never the newest or a recent hit,
        // and its place comes from the plan and not from the time of the build.
        foreach ((CorpusPlan plan, long oldestDays) in new[] { (AllKindsHub(), 60L), (AllKindsBystander(), 730L) })
        {
            CorpusPopulation population = plan.Population!;
            Assert.Equal(oldestDays * 86_400L, population.OldestDatedAgeSeconds);
            DateTime oldestMail = Dated(plan).Select(o => plan.Describe(o).ReceivedUtc).Min();
            List<DateTime> planned = Undated(plan).Select(o => population.PlannedDeliveryUtc(o)).Where(d => d != null).Select(d => d!.Value).ToList();
            Assert.Equal(Undated(plan).Count() * 2 / 3, planned.Count);
            Assert.All(planned, d => Assert.True(d < oldestMail, $"{d:O} is not older than the oldest mail, {oldestMail:O}"));
            Assert.All(planned, d => Assert.True(d <= Anchor.AddDays(-(oldestDays + 1)), $"{d:O} is less than a day beyond the oldest band"));
            Assert.Equal(planned.Count, planned.Distinct().Count());
            Assert.All(planned, d => Assert.Equal(DateTimeKind.Utc, d.Kind));

            // Another anchor moves every one of them by the same amount.
            CorpusPlan later = new(plan.Options with { AnchorUtc = Anchor.AddDays(3) });
            foreach (int o in Undated(plan).Where(o => population.PlannedDeliveryUtc(o) != null))
            {
                Assert.Equal(population.PlannedDeliveryUtc(o)!.Value.AddDays(3), later.Population!.PlannedDeliveryUtc(o));
            }
        }

        // The test of the widened search needs twelve undated rows in its store (T2/OrderKeyContest). The bystander's
        // fourteen contacts are enough, and the hub's four are not. The hub gets no more of them, because a search of
        // it has to stay under 100 hits.
        Assert.Equal(14, Undated(AllKindsBystander()).Count(o => AllKindsBystander().Describe(o).Kind == CorpusItemKind.Contact));
        Assert.NotNull(OrderKeyContest.Size(14));
        Assert.Null(OrderKeyContest.Size(4));
    }

    [Fact]
    public void TheAllKindsOption_IsRefusedWhereItDescribesNothing_OrBesideAnotherUndatedSet()
    {
        ArgumentException identity = Assert.Throws<ArgumentException>(
            () => Plan(CorpusPopulationKind.Identity, IdentityStore, 8383, allKinds: true));
        Assert.Contains("--all-kinds", identity.Message, StringComparison.Ordinal);
        Assert.Contains("one undated set", Assert.Throws<ArgumentException>(
            () => Plan(CorpusPopulationKind.Hub, HubStore, undated: true, allKinds: true)).Message, StringComparison.Ordinal);
        Assert.Contains("one undated set", Assert.Throws<ArgumentException>(
            () => Plan(CorpusPopulationKind.Bystander, BystanderStore, 8282, contacts: true, allKinds: true)).Message, StringComparison.Ordinal);

        // The command line: --all-kinds reaches the plan, and needs a population.
        CorpusOptions hub = CorpusOptions.Parse(new[] { "--population", "hub", "--store", HubStore, "--corpus-id", "hub-x", "--seed", "1", "--anchor", "2026-10-03T08:00:00Z", "--all-kinds" });
        Assert.True(hub.AllKinds);
        Assert.True(hub.ToPlanOptions().IncludeAllKinds);
        Assert.False(hub.ToPlanOptions().IncludeUndatedContacts);
        Assert.Equal(68, new CorpusPlan(hub.ToPlanOptions()).FixedItemCount);
        CorpusOptions corpus = CorpusOptions.Parse(new[] { "--corpus-id", "vm-x", "--seed", "1", "--anchor", "2026-10-03", "--all-kinds" });
        Assert.Contains("--all-kinds needs --population", Assert.Throws<ArgumentException>(() => corpus.ToPlanOptions()).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheAllKindsProbe_RequiresTheAppointmentAndTheTaskToKeepTheDateWrittenToThem()
    {
        IReadOnlyList<CorpusItemKind> kinds = CorpusItemKinds.Undated;
        DateTime written = Anchor.AddDays(-61);
        CorpusUndatedProbe Landed(CorpusItemKind kind) =>
            new CorpusUndatedProbe(kind, true, true, true, HasNoDeliveryTime: false, true, true, null, null, StoreTableSaysUndated: false)
            {
                PlannedDeliveryUtc = kind == CorpusItemKind.Contact ? null : written,
                DeliveryReadBackUtc = kind == CorpusItemKind.Contact ? null : written,
            };
        CorpusUndatedProbe[] measured = kinds.Select(Landed).ToArray();

        (bool proceed, string message) = CorpusUndatedFidelity.Decide(kinds, measured, CorpusUndatedCriterion.IndexDatesAsPlanned);
        Assert.True(proceed, message);
        Assert.Contains("took the delivery time written to them", message, StringComparison.Ordinal);
        Assert.Contains("plannedDelivery=" + CorpusManifest.FormatUtc(written), CorpusUndatedFidelity.Line(measured[0]), StringComparison.Ordinal);

        // After a write that Outlook refused, or a date that reads back otherwise or not at all, the build could not
        // date the item as planned. So it is refused before an item is made.
        foreach ((Func<CorpusUndatedProbe, CorpusUndatedProbe> spoil, string why) in new (Func<CorpusUndatedProbe, CorpusUndatedProbe>, string)[]
        {
            (p => p with { DeliveryWriteRefused = "UnauthorizedAccessException: does not support this operation" }, "Outlook refused the write"),
            (p => p with { DeliveryReadBackUtc = written.AddHours(2) }, "it reads back " + CorpusManifest.FormatUtc(written.AddHours(2))),
            (p => p with { DeliveryReadBackUtc = null }, "it reads back no delivery time"),
            (p => p with { PlannedDeliveryUtc = null, DeliveryReadBackUtc = null }, "wrote it no planned delivery time"),
        })
        {
            CorpusUndatedProbe[] spoiled = measured.Select(p => p.Kind == CorpusItemKind.Task ? spoil(p) : p).ToArray();
            (bool refused, string text) = CorpusUndatedFidelity.Decide(kinds, spoiled, CorpusUndatedCriterion.IndexDatesAsPlanned);
            Assert.False(refused);
            Assert.Contains("TASK", text, StringComparison.Ordinal);
            Assert.Contains(why, text, StringComparison.Ordinal);
        }

        // Within the index's own tolerance it has landed.
        Assert.True(CorpusUndatedFidelity.Decide(
            kinds,
            measured.Select(p => p.Kind == CorpusItemKind.Task ? p with { DeliveryReadBackUtc = written.AddSeconds(1) } : p).ToArray(),
            CorpusUndatedCriterion.IndexDatesAsPlanned).Proceed);
    }

    [Fact]
    public void TheAllKindsReadBack_HoldsTheAppointmentsAndTasksToTheirPlannedInstant()
    {
        CorpusPlan hub = AllKindsHub();
        int count = hub.FixedItemCount!.Value;
        List<CorpusEnrichmentObservation> seen = PerfectReadBack(hub)
            .Select(o => hub.Describe(o.Ordinal).IsUndated
                ? o with { HasDeliveryTime = true, DeliveryUtc = hub.Population!.PlannedDeliveryUtc(o.Ordinal) ?? Anchor.AddSeconds(30) }
                : o)
            .ToList();
        CorpusEnrichmentReport report = CorpusEnrichmentCheck.Compare(hub, count, seen);
        Assert.Equal(12, report.UndatedPlanned);
        Assert.Equal(8, report.UndatedDatedAsPlanned);
        Assert.Equal(0, report.UndatedDeliveryMismatches);
        Assert.Equal(4, report.UndatedDatedInTheStore);
        Assert.Equal(0, report.UndatedCarryingADate);
        (bool clean, string message) = CorpusEnrichmentCheck.Decide(report);
        Assert.True(clean, message);
        Assert.Contains("8 appointment(s) and task(s) carry their planned delivery time", message, StringComparison.Ordinal);
        Assert.Contains("the 4 contact(s)", message, StringComparison.Ordinal);

        // A task that carries the time of its creation is a fault, not a note.
        int task = Undated(hub).Last();
        Assert.Equal(CorpusItemKind.Task, hub.Describe(task).Kind);
        seen[task - 1] = seen[task - 1] with { DeliveryUtc = Anchor.AddSeconds(45) };
        (bool wrong, string why) = CorpusEnrichmentCheck.Decide(CorpusEnrichmentCheck.Compare(hub, count, seen));
        Assert.False(wrong);
        Assert.Contains("do not carry their PLANNED delivery time", why, StringComparison.Ordinal);
    }

    [Fact]
    public void TheAllKindsIndexCoverage_IsReadyOnlyWhenTheIndexDatesThemWhereThePlanDoes()
    {
        CorpusPlan hub = AllKindsHub();
        int count = hub.FixedItemCount!.Value;
        List<CorpusIndexedRow> AsPlanned() => Ordinals(hub)
            .Select(o => new CorpusIndexedRow(
                o,
                hub.Describe(o).IsUndated ? hub.Population!.PlannedDeliveryUtc(o) : hub.Describe(o).ReceivedUtc))
            .ToList();

        CorpusIndexCoverageReport all = CorpusIndexCoverage.Compare(hub, count, AsPlanned(), null);
        (bool complete, string message) = CorpusIndexCoverage.Decide(all);
        Assert.True(complete, message);
        Assert.Equal(4, all.UndatedPlanned);
        Assert.Equal(4, all.UndatedIndexed);
        Assert.Equal(0, all.UndatedIndexedWithADate);
        Assert.Equal(8, all.PlannedDated);
        Assert.Equal(8, all.PlannedDatedAsPlanned);
        Assert.Contains("(4 of them undated; 4 of those in the index, 4 with no received date; 8 appointment(s) and task(s) dated by "
            + "the plan, 8 of them at their planned instant in the index)", message, StringComparison.Ordinal);
        Assert.Equal(Anchor.AddMinutes(-1), all.NewestIndexedUtc);

        // An appointment that the index dates at its creation is not ready. The wait then ends in a refusal, and not
        // in a run on a hub with another order than the plan's.
        List<CorpusIndexedRow> rows = AsPlanned();
        int appointment = Undated(hub).First();
        Assert.Equal(CorpusItemKind.Appointment, hub.Describe(appointment).Kind);
        rows[appointment - 1] = rows[appointment - 1] with { DateReceivedUtc = Anchor.AddSeconds(40) };
        CorpusIndexCoverageReport creationDated = CorpusIndexCoverage.Compare(hub, count, rows, null);
        (bool ready, string why) = CorpusIndexCoverage.Decide(creationDated);
        Assert.False(ready);
        Assert.Equal(1, creationDated.PlannedDatedMismatched);
        Assert.Contains("NOT YET: 1 appointment(s) or task(s) carry ANOTHER date", why, StringComparison.Ordinal);
        Assert.Equal(Anchor.AddMinutes(-1), creationDated.NewestIndexedUtc);

        // And one with no row at all is simply missing, like any other ordinal.
        rows.RemoveAt(appointment - 1);
        Assert.Contains(appointment, CorpusIndexCoverage.Compare(hub, count, rows, null).Missing);
    }

    [Fact]
    public void ThePlanSheet_SaysWhichKindsAreUndatedAndWhichAreDatedByThePlan()
    {
        CorpusOptions cli = CorpusOptions.Parse(new[] { "--population", "bystander", "--store", BystanderStore, "--corpus-id", "bystander-x", "--seed", "8282", "--anchor", "2026-10-03T08:00:00Z", "--all-kinds" });
        using var output = new StringWriter(CultureInfo.InvariantCulture);
        Assert.Equal(0, CorpusCommands.RunPlan(cli, output));
        string sheet = output.ToString();
        Assert.Contains("  items                 : 342", sheet, StringComparison.Ordinal);
        Assert.Contains("undated items         : appointment=14, contact=14, task=14 - the contacts UNDATED in the index", sheet, StringComparison.Ordinal);
        Assert.Contains("DATED at planned instants older than every mail item, from 2024-10-02T08:00:00Z back (D62 (b)", sheet, StringComparison.Ordinal);
    }

    private static string Render(CorpusPlan plan)
    {
        var sb = new StringBuilder();
        foreach (int o in Ordinals(plan))
        {
            CorpusItemSpec s = plan.Describe(o);
            sb.Append(o).Append('|').Append(s.FolderId).Append('|').Append(s.Kind).Append('|').Append(s.Subject).Append('|')
                .Append(CorpusManifest.FormatUtc(s.ReceivedUtc)).Append('|').Append(CorpusManifest.FormatUtc(s.SentUtc))
                .Append('|').Append(s.IsRead).Append('|').Append(Body(plan, o)).Append('|');
            CorpusUndatedDetail? detail = plan.UndatedDetail(o);
            if (detail != null)
            {
                sb.Append("undated:").Append(detail.Kind)
                    .Append(':').Append(detail.AppointmentStartUtc == null ? "-" : CorpusManifest.FormatUtc(detail.AppointmentStartUtc.Value))
                    .Append(':').Append(detail.AppointmentMinutes?.ToString(CultureInfo.InvariantCulture) ?? "-")
                    .Append(':').Append(detail.ContactFullName ?? "-");
            }
            else
            {
                sb.Append(plan.Enrich(o)!.Render());
            }

            sb.Append('\n');
        }

        return sb.ToString();
    }

    private static string Sha256(string text) => Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));

    // ================================================================ every item is a corpus item

    [Theory]
    [InlineData(CorpusPopulationKind.Hub)]
    [InlineData(CorpusPopulationKind.Bystander)]
    [InlineData(CorpusPopulationKind.Identity)]
    public void EverySubject_CarriesTheCorpusTagsAndParsesBackToItsOrdinal_AndNeverTheArtifactTag(CorpusPopulationKind kind)
    {
        CorpusPlan plan = Plan(kind, HubStore);
        foreach (int o in Ordinals(plan))
        {
            string subject = plan.Describe(o).Subject;
            Assert.StartsWith(CorpusPlan.SubjectTag, subject, StringComparison.Ordinal);
            Assert.True(CorpusPlan.TryParseOrdinal(subject, plan.Options.CorpusId, out int parsed));
            Assert.Equal(o, parsed);
            Assert.Equal(subject, plan.BuildSubject(o));
            Assert.DoesNotContain(LiveArtifactSweep.TagText, subject, StringComparison.Ordinal);
            Assert.False(HubCorpus.IsTestArtifact(subject));
        }
    }

    [Fact]
    public void AnOrdinalOutsideThePopulation_IsRefused()
    {
        CorpusPlan hub = Hub();
        Assert.Throws<ArgumentOutOfRangeException>(() => hub.Describe(hub.FixedItemCount!.Value + 1));
        Assert.Throws<ArgumentOutOfRangeException>(() => hub.Describe(0));
    }

    [Fact]
    public void ACorpusIdContainingAPopulationWord_IsRefused()
    {
        // The id is in every subject, so a body word in it would be in every subject too.
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => Plan(CorpusPopulationKind.Hub, HubStore, id: "invoice-hub"));
        Assert.Contains("invoice", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void APopulationWithoutAnOwner_IsRefused()
    {
        Assert.Throws<ArgumentException>(() => new CorpusPlan(
            new CorpusPlanOptions("hub-x", 1, Anchor) { Population = CorpusPopulationKind.Hub }));
    }

    [Fact]
    public void BodiesAndSubjectsAreAscii_AndSubmitNeverFollowsDelivery_AndNothingIsAfterTheAnchor()
    {
        foreach (CorpusPlan plan in new[] { Hub(), Bystander(), Identity() })
        {
            foreach (int o in Ordinals(plan))
            {
                CorpusItemSpec s = plan.Describe(o);
                string body = Body(plan, o);
                Assert.All(s.Subject + body, c => Assert.True(c < 0x7F));
                Assert.Equal(body.Length, s.BodyBytes);
                Assert.True(s.SentUtc <= s.ReceivedUtc);
                Assert.True(s.ReceivedUtc < Anchor);
            }
        }
    }

    // ================================================================ the owner, and addressing

    [Fact]
    public void AStoreNamedAsAnAddress_IsItsOwnersAddress_AndAnyOtherNameGetsAnInvalidAddress()
    {
        Assert.Equal(new CorpusMailboxOwner(HubStore, HubStore), CorpusMailboxOwner.ForStore(HubStore));
        CorpusMailboxOwner named = CorpusMailboxOwner.ForStore("OutlookAI Bystander");
        Assert.Equal("OutlookAI Bystander", named.Name);
        Assert.Equal("outlookai.bystander@" + CorpusMailboxOwner.FallbackDomain, named.Address);
        Assert.Throws<ArgumentException>(() => CorpusMailboxOwner.ForStore("!!!"));
    }

    [Fact]
    public void AnOwnerWhoseNameIsAnAddress_IsAddedAsTheBareAddress_AndEveryoneElseByNameAndAddress()
    {
        // Outlook does not resolve "tier@vm.invalid <tier@vm.invalid>": the recipient stays without an address. It
        // does resolve the control, "Kester Wren <kester.wren@margie.invalid>".
        CorpusMailboxOwner owner = CorpusMailboxOwner.ForStore(HubStore);
        Assert.Equal(HubStore, new CorpusCorrespondent(owner.Name, owner.Address).ToRecipientSpec());
        Assert.Equal("Kester Wren <kester.wren@margie.invalid>",
            new CorpusCorrespondent("Kester Wren", "kester.wren@margie.invalid").ToRecipientSpec());

        // Upper and lower case count as the same, and a name that could be read as a part of an address is left out.
        Assert.Equal("tier@vm.invalid", new CorpusCorrespondent("TIER@VM.INVALID", "tier@vm.invalid").ToRecipientSpec());
        Assert.Equal("x@vm.invalid", new CorpusCorrespondent("someone@else.invalid", "x@vm.invalid").ToRecipientSpec());
        Assert.Equal("x@vm.invalid", new CorpusCorrespondent("A <b>", "x@vm.invalid").ToRecipientSpec());

        // In a header, for attachments and the plan's own text, the form stays Name <address>.
        Assert.Equal(HubStore + " <" + HubStore + ">", new CorpusCorrespondent(owner.Name, owner.Address).ToAddressSpec());

        // A correspondent keeps its display name in the recipient row.
        foreach (CorpusCorrespondent c in CorpusPopulation.Correspondents.Append(CorpusPopulation.NoticeSender))
        {
            Assert.Equal(c.ToAddressSpec(), c.ToRecipientSpec());
        }

        // The owner is in the To line of received mail in the hub, so this is no rare case.
        CorpusPlan hub = Hub();
        Assert.Contains(Dated(hub), o => hub.Enrich(o)!.Recipients.Any(r =>
            r.Kind == CorpusRecipientKind.To && string.Equals(r.Person.Address, HubStore, StringComparison.Ordinal)
            && r.Person.ToRecipientSpec() == HubStore));
    }

    [Fact]
    public void EveryAddressAPopulationCanWrite_IsUnderDotInvalid()
    {
        // RFC 2606: .invalid cannot resolve, so a population item can never address anybody real.
        foreach (CorpusCorrespondent c in CorpusPopulation.Correspondents.Append(CorpusPopulation.NoticeSender))
        {
            Assert.EndsWith(".invalid", c.Address, StringComparison.Ordinal);
        }

        Assert.EndsWith(".invalid", CorpusMailboxOwner.FallbackDomain, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(CorpusPopulationKind.Hub, HubStore)]
    [InlineData(CorpusPopulationKind.Bystander, BystanderStore)]
    [InlineData(CorpusPopulationKind.Identity, IdentityStore)]
    public void EveryReceivedItemIsAddressedToTheOwner_AndEverySentItemIsFromThem(CorpusPopulationKind kind, string store)
    {
        // How a small store is found at all: IndexSearchService.TryDiscoverStoreScopeByAddress looks for mail whose
        // recipient address or sender contains the store's name. The sample of rows that finds large stores misses
        // small ones.
        CorpusPlan plan = Plan(kind, store);
        int received = 0;
        int sent = 0;
        foreach (int o in Dated(plan))
        {
            CorpusItemEnrichment e = plan.Enrich(o)!;
            if (string.Equals(e.Sender.Address, store, StringComparison.OrdinalIgnoreCase))
            {
                sent++;
                Assert.Equal(5, plan.Describe(o).FolderId);
                Assert.NotEmpty(e.Recipients);
            }
            else
            {
                received++;
                Assert.Contains(e.Recipients, r => r.Kind == CorpusRecipientKind.To
                    && string.Equals(r.Person.Address, store, StringComparison.OrdinalIgnoreCase));
            }
        }

        Assert.True(received > 0 && sent > 0, $"{kind}: {received} received, {sent} sent");
    }

    // ================================================================ the hub, test by test

    [Fact]
    public void TheHubStaysSmallEnoughForEveryTestThatCountsIt_AndBigEnoughToPage()
    {
        CorpusPlan hub = Hub();
        int items = hub.FixedItemCount!.Value;
        int attachments = Dated(hub).Sum(o => hub.Enrich(o)!.Attachments.Count);

        // Search_TopOne_OnHubStore wants 2 to 99 hits, mails and attachments together, with room for the drafts that
        // other tests keep in the hub during a run. Every item counts, because a search of a store returns items of
        // every class.
        Assert.InRange(items + attachments, 2, HubSearchRowCeiling);

        // Below one page of 100, with the same room.
        Assert.InRange(items, 5, 100 - 20);
    }

    [Fact]
    public void TheHubOffersTheOracleItsTerms()
    {
        // LiveCompletenessOracleTests wants at least three clean terms, the rarest of them in some mail.
        List<ComWalkedItem> walk = Walk(Hub());
        IReadOnlyList<string> ranked = HubCorpus.RankedCleanTerms(walk);
        Assert.True(ranked.Count >= 3, $"only {ranked.Count} clean terms");
        Assert.Contains(walk, i => HubCorpus.WordRegex(ranked[^1]).IsMatch(HubCorpus.TextOf(i)));

        // Every mail has a ReceivedTime, so the walk and what the oracle compares with are the same set.
        // Appointments, contacts and tasks are other classes and never reach the walk.
        List<ComWalkedItem> mail = MailWalk(Hub());
        Assert.Equal(0, mail.Count(i => i.ReceivedTime == null));
        Assert.Equal(mail.Count, walk.Count);
        Assert.All(walk, i => Assert.NotNull(i.ReceivedTime));
    }

    [Fact]
    public void SubjectWordsNeverOccurInABody_AndBodyWordsNeverInASubject()
    {
        // LiveSearchInTests.AllTiers_SubjectOnlyAndBodyOnlyTerms and the probe of two terms in LiveSweepScopeTests
        // need a word that is in one field and nowhere in the other, also not as a part of a word. Checked for the
        // whole vocabulary, and with the undated items, which add words to it.
        foreach (CorpusPlan plan in new[] { Hub(undated: true), Bystander(undated: true), Identity() })
        {
            List<string> subjects = Ordinals(plan).Select(o => plan.Describe(o).Subject.ToLowerInvariant()).ToList();
            List<string> bodies = Ordinals(plan).Select(o => Body(plan, o).ToLowerInvariant()).ToList();
            foreach (string word in CorpusPopulation.SubjectVocabulary.Append(CorpusPopulation.SubjectOnlyTerm))
            {
                Assert.DoesNotContain(bodies, b => b.Contains(word, StringComparison.Ordinal));
            }

            foreach (string word in CorpusPopulation.BodyVocabulary.Concat(CorpusPopulation.BodyFillerWords.Where(w => w.Length >= 4)))
            {
                Assert.DoesNotContain(subjects, s => s.Contains(word, StringComparison.Ordinal));
            }

            // And the undated items keep the same split within their own vocabulary.
            foreach (string word in CorpusPopulation.UndatedSubjectVocabulary)
            {
                Assert.DoesNotContain(bodies, b => b.Contains(word, StringComparison.Ordinal));
            }

            foreach (string word in CorpusPopulation.UndatedBodyVocabulary)
            {
                Assert.DoesNotContain(subjects, s => s.Contains(word, StringComparison.Ordinal));
            }
        }
    }

    [Fact]
    public void TheUndatedVocabulary_AndEverythingADatedItemCarries_NeverMeet()
    {
        // The live tests that take terms from the hub's mail compare with received mail alone. An undated item with
        // such a term would be a hit that they do not expect. So neither vocabulary has a word of the other, also not
        // as a part of a word, in any text that a dated item carries: subject, body, attachments and their names,
        // people and addresses.
        foreach (CorpusPlan plan in new[] { Hub(undated: true), Bystander(undated: true), Identity() })
        {
            var datedText = new StringBuilder();
            foreach (int o in Dated(plan))
            {
                CorpusItemEnrichment e = plan.Enrich(o)!;
                datedText.Append(plan.Describe(o).Subject).Append('\n').Append(Body(plan, o)).Append('\n')
                    .Append(e.Sender.Name).Append(' ').Append(e.Sender.Address).Append('\n');
                foreach (CorpusRecipient r in e.Recipients)
                {
                    datedText.Append(r.Person.Name).Append(' ').Append(r.Person.Address).Append('\n');
                }

                foreach (CorpusAttachment a in e.Attachments)
                {
                    datedText.Append(a.FileName).Append(' ').Append(a.Text).Append('\n');
                }
            }

            string dated = datedText.ToString().ToLowerInvariant();
            foreach (string word in CorpusPopulation.UndatedSubjectVocabulary.Concat(CorpusPopulation.UndatedBodyVocabulary))
            {
                Assert.DoesNotContain(word, dated, StringComparison.Ordinal);
            }

            // Nor has an undated item a word of four letters or more from a dated one, which is what every test picks
            // its terms from. Only the words of the corpus tag are in every subject. A test that meets those in an
            // undated item leaves the item out by its class or its date.
            var tagTokens = new HashSet<string>(
                Tokens(CorpusPlan.SubjectTag + CorpusPlan.CorpusTagOpen + plan.Options.CorpusId), StringComparer.Ordinal);
            var datedTokens = new HashSet<string>(Tokens(dated), StringComparer.Ordinal);
            foreach (int o in Undated(plan))
            {
                string text = (plan.Describe(o).Subject + "\n" + Body(plan, o) + "\n" + plan.UndatedDetail(o)!.ContactFullName).ToLowerInvariant();
                foreach (string token in Tokens(text).Where(t => !tagTokens.Contains(t)))
                {
                    Assert.False(datedTokens.Contains(token), $"{plan.Population!.Kind} ordinal {o}: '{token}' is also a dated item's word");
                }
            }
        }
    }

    [Fact]
    public void TheUndatedItems_AreFourOfEachKindInTheHub_FourteenOfEachInTheBystander_NoneForIdentity()
    {
        // LiveOrderKeyCollationTests measure where a row without a received date sorts. The hub has every undated
        // kind, and the bystander has the number that takes, because a search of the hub has to stay under 100 hits.
        CorpusPlan hub = Hub(undated: true);
        Assert.Equal(new[] { CorpusItemKind.Appointment, CorpusItemKind.Contact, CorpusItemKind.Task }, CorpusItemKinds.Undated);
        Assert.Equal(CorpusItemKinds.Undated, hub.Population!.UndatedKinds);
        foreach (CorpusItemKind kind in CorpusItemKinds.Undated)
        {
            Assert.Equal(4, Undated(hub).Count(o => hub.Describe(o).Kind == kind));
        }

        Assert.Equal(Enumerable.Range(57, 12), Undated(hub));

        CorpusPlan bystander = Bystander(undated: true);
        Assert.Equal(CorpusItemKinds.Undated, bystander.Population!.UndatedKinds);
        Assert.Equal(42, Undated(bystander).Count());

        // The test of the widened search sizes its search by the undated rows it counts, and needs twelve
        // (T2/OrderKeyContest).
        Assert.NotNull(OrderKeyContest.Size(Undated(bystander).Count()));

        // None of them is mail. Outlook files a new unsent mail in the Drafts of the profile's default store at its
        // first save, and a population is never built in the default store.
        foreach (CorpusPlan plan in new[] { hub, bystander })
        {
            Assert.DoesNotContain(Undated(plan), o => plan.Describe(o).Kind == CorpusItemKind.Mail);
        }

        Assert.Empty(Undated(Identity()));
        Assert.Empty(Identity().Population!.UndatedKinds);
    }

    [Theory]
    [InlineData(CorpusPopulationKind.Hub, HubStore)]
    [InlineData(CorpusPopulationKind.Bystander, BystanderStore)]
    public void EveryUndatedItem_LivesInItsKindsFolder_CarriesNoDate_AndHasNoSenderOrRecipient(CorpusPopulationKind kind, string store)
    {
        CorpusPlan plan = Plan(kind, store, undated: true);
        Assert.NotEmpty(Undated(plan));
        foreach (int o in Undated(plan))
        {
            CorpusItemSpec spec = plan.Describe(o);
            Assert.True(spec.IsUndated);
            Assert.Equal(CorpusItemKinds.FolderIdOf(spec.Kind), spec.FolderId);
            Assert.Equal(CorpusItemSpec.UndatedInstant, spec.ReceivedUtc);
            Assert.Equal(CorpusItemSpec.UndatedInstant, spec.SentUtc);
            Assert.True(spec.IsRead);
            Assert.StartsWith("undated-", spec.DateBand, StringComparison.Ordinal);
            Assert.Null(plan.Enrich(o));

            CorpusUndatedDetail detail = plan.UndatedDetail(o)!;
            Assert.Equal(spec.Kind, detail.Kind);
            if (spec.Kind == CorpusItemKind.Appointment)
            {
                // In the past as seen from the anchor, so that no reminder can be due.
                Assert.True(detail.AppointmentStartUtc < Anchor, $"ordinal {o} starts at {detail.AppointmentStartUtc:O}");
                Assert.Contains(detail.AppointmentMinutes, new int?[] { 30, 60 });
                Assert.Equal(0, detail.AppointmentStartUtc!.Value.Minute);
            }
            else
            {
                Assert.Null(detail.AppointmentStartUtc);
                Assert.Null(detail.AppointmentMinutes);
            }

            // A contact's name carries the whole subject with its tags. So from whichever field Outlook makes the
            // contact's subject, a teardown can still find and delete it.
            Assert.Equal(spec.Kind == CorpusItemKind.Contact ? spec.Subject : null, detail.ContactFullName);
        }

        foreach (int o in Dated(plan))
        {
            Assert.Null(plan.UndatedDetail(o));
            Assert.NotNull(plan.Enrich(o));
        }
    }

    [Fact]
    public void EveryHubItemOffersTheCrossColumnSplitTheSweepScopeTestLooksFor()
    {
        // LiveSweepScopeTests.SelectCrossColumnProbe looks for an item with a subject that no other has, a word of 5
        // to 20 letters in it that is not in its own body, and a word in its body that is not in its own subject.
        CorpusPlan hub = Hub();
        List<string> subjects = Ordinals(hub).Select(o => hub.Describe(o).Subject).ToList();
        Assert.Equal(subjects.Count, subjects.Distinct(StringComparer.Ordinal).Count());
        foreach (int o in Ordinals(hub))
        {
            string subject = hub.Describe(o).Subject;
            string body = Body(hub, o);
            Assert.Contains(Tokens(subject, 5, 20), t => body.IndexOf(t, StringComparison.OrdinalIgnoreCase) < 0);
            Assert.Contains(Tokens(body, 5, 20), t => subject.IndexOf(t, StringComparison.OrdinalIgnoreCase) < 0);
        }
    }

    [Fact]
    public void NothingOutsideAnItemsOwnPlainText_CarriesATermTheOracleCouldPick()
    {
        // The completeness oracle takes its terms from subjects and bodies, and allows only a few hits on an item
        // that has the term in neither, because the index also reads attachments, file names and addresses. So a word
        // of the hub's subjects and bodies is in those fields of an item only when that item's own text has it too.
        CorpusPlan hub = Hub();
        var plainTokens = new HashSet<string>(
            Dated(hub).SelectMany(o => Tokens(hub.Describe(o).Subject + "\n" + Body(hub, o))), StringComparer.Ordinal);
        foreach (int o in Dated(hub))
        {
            CorpusItemEnrichment e = hub.Enrich(o)!;
            var own = new HashSet<string>(Tokens(hub.Describe(o).Subject + "\n" + Body(hub, o)), StringComparer.Ordinal);
            var hidden = new StringBuilder();
            hidden.Append(e.Sender.Name).Append(' ').Append(e.Sender.Address).Append(' ');
            foreach (CorpusRecipient r in e.Recipients)
            {
                hidden.Append(r.Person.Name).Append(' ').Append(r.Person.Address).Append(' ');
            }

            foreach (CorpusAttachment a in e.Attachments)
            {
                hidden.Append(a.FileName).Append(' ').Append(a.Text).Append(' ');
            }

            foreach (string token in Tokens(hidden.ToString()))
            {
                Assert.False(
                    plainTokens.Contains(token) && !own.Contains(token),
                    $"ordinal {o}: '{token}' is in the hub's plain text and in this item's hidden fields, but not in its own plain text");
            }
        }
    }

    [Fact]
    public void TheSubjectOnlyProbePopulation_IsExactlyWhatTheSf6TestsAssume()
    {
        CorpusPlan hub = Hub();
        CorpusSubjectOnlyProbe probe = hub.Population!.SubjectOnlyProbe!;
        Assert.Equal("Inbox/" + CorpusManifest.CreatedFolderPrefix + "-Notices", probe.FolderPath);
        Assert.Equal(CorpusPopulation.SubjectOnlyTerm, probe.SubjectTerm);
        Assert.Equal(CorpusPopulation.SubjectOnlySenderFragment, probe.SenderFragment);

        // Sf6DiscoveryCase_IndexTier_HalfAWordFindsTheSubjectToo leaves its last two letters off.
        Assert.True(probe.SubjectTerm.Length >= 5);
        string stem = probe.SubjectTerm[..^2];

        List<int> members = Ordinals(hub).Where(o => hub.Describe(o).FolderId == probe.FolderId).ToList();
        Assert.True(members.Count >= 5, $"only {members.Count} members");
        foreach (int o in members)
        {
            CorpusItemEnrichment e = hub.Enrich(o)!;

            // Every member is found by the term in its subject, as a whole word.
            Assert.Matches(HubCorpus.WordRegex(probe.SubjectTerm), hub.Describe(o).Subject);

            // It is never in the body, also not as the half word that test searches for.
            string body = Body(hub, o).ToLowerInvariant();
            Assert.DoesNotContain(probe.SubjectTerm, body, StringComparison.Ordinal);
            Assert.DoesNotContain(Tokens(body, 1), t => t.StartsWith(stem, StringComparison.Ordinal));

            // The tests know what to expect by the sender: every member, and nothing else in the folder, comes from
            // the one sender whose name and address carry the fragment as a word.
            Assert.Equal(CorpusPopulation.NoticeSender, e.Sender);
            Assert.Contains(probe.SenderFragment, Tokens(e.Sender.Name, 1));
            Assert.StartsWith(probe.SenderFragment + "@", e.Sender.Address, StringComparison.Ordinal);

            // Rows of attachments would be counted as well. There are none.
            Assert.Empty(e.Attachments);
        }

        // The fragment and the term appear nowhere else in the hub, so a from:/term count is the folder's.
        foreach (int o in Ordinals(hub).Except(members))
        {
            Assert.DoesNotContain(probe.SubjectTerm, hub.Describe(o).Subject, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain(probe.SubjectTerm, Body(hub, o), StringComparison.OrdinalIgnoreCase);
            Assert.NotEqual(CorpusPopulation.NoticeSender, hub.Enrich(o)?.Sender);
        }
    }

    [Fact]
    public void TheProbeTerm_HitsBodiesAndOneTextAttachmentWhoseParentCarriesItToo()
    {
        // A guest's probeTerm names this word. LiveMailServiceTests.AttachmentHit_ReadParent_SaveToScratch needs an
        // attachment that carries it, and the check for the oracle above needs it in the text of that attachment's
        // mail too.
        CorpusPlan hub = Hub();
        Assert.Contains(CorpusPopulation.ProbeTerm, CorpusPopulation.BodyVocabulary);
        int carriers = 0;
        foreach (int o in Dated(hub))
        {
            foreach (CorpusAttachment a in hub.Enrich(o)!.Attachments.Where(a => a.Kind == CorpusAttachmentKind.Text))
            {
                if (a.Text!.Contains(CorpusPopulation.ProbeTerm, StringComparison.Ordinal))
                {
                    carriers++;
                    Assert.Contains(CorpusPopulation.ProbeTerm, Body(hub, o), StringComparison.Ordinal);
                }
            }
        }

        Assert.Equal(1, carriers);
        Assert.Contains(Ordinals(hub), o => Body(hub, o).Contains(CorpusPopulation.ProbeTerm, StringComparison.Ordinal));

        // Never in an undated item: other tests search for it in every store, and read the mail of the attachment
        // they find. Asked of the hub with its undated items, because the hub as it is built has none.
        CorpusPlan full = Hub(undated: true);
        Assert.NotEmpty(Undated(full));
        Assert.DoesNotContain(Undated(full), o => (full.Describe(o).Subject + Body(full, o)).Contains(CorpusPopulation.ProbeTerm, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void TheHubCarriesEveryAttachmentKindTheOldKindFilterDropped_AndAMultiAttachmentMail()
    {
        // LiveAttachmentKindRecallTests need each of these kinds, and
        // LiveIndexSearchTests.FilterShapes_ReadAndAttachmentFlags_WorkUnder2s needs a mail with attachments in the
        // first indexed store, which is the hub.
        CorpusPlan hub = Hub();
        string[] previouslyDropped = { ".png", ".ics", ".eml" };
        List<CorpusAttachment> all = Dated(hub).SelectMany(o => hub.Enrich(o)!.Attachments).ToList();
        foreach (CorpusAttachmentKind kind in Enum.GetValues<CorpusAttachmentKind>())
        {
            Assert.Contains(all, a => a.Kind == kind);
        }

        foreach (string extension in previouslyDropped)
        {
            Assert.Contains(all, a => a.FileName.EndsWith(extension, StringComparison.Ordinal));
        }

        Assert.Contains(Dated(hub), o => hub.Enrich(o)!.Attachments.Count >= 3);
        Assert.All(all, a => Assert.True(a.Length > 0));
        Assert.Equal(all.Count, all.Select(a => a.FileName).Distinct(StringComparer.OrdinalIgnoreCase).Count());
    }

    [Fact]
    public void TheHubHasUnreadAndReadMail_ForTheUnreadFilterAndForShowMe()
    {
        CorpusPlan hub = Hub();
        Assert.Contains(Ordinals(hub), o => !hub.Describe(o).IsRead);
        Assert.Contains(Ordinals(hub), o => hub.Describe(o).IsRead);
    }

    [Fact]
    public void TheNewestHubItemIsOneMinuteBeforeTheAnchor_AndBelongsToAConversation()
    {
        // LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier can see that a date was read as local time only
        // while the newest mail is younger than the machine's offset from UTC.
        // LiveMailServiceTests.Thread_IndexPath_AndComFallback picks the newest hit that has a conversation.
        CorpusPlan hub = Hub();
        int newest = Ordinals(hub).OrderByDescending(o => hub.Describe(o).ReceivedUtc).First();
        Assert.Equal(Anchor.AddMinutes(-1), hub.Describe(newest).ReceivedUtc);
        Assert.NotNull(hub.Enrich(newest)!.ThreadKey);
        Assert.Contains(Ordinals(hub), o => hub.Describe(o).ReceivedUtc > Anchor.AddDays(-30));
    }

    [Fact]
    public void Conversations_ShareOneHeaderPerThread_AndGrowOneChildBlockPerReply()
    {
        foreach (CorpusPlan plan in new[] { Hub(), Bystander() })
        {
            var headers = new Dictionary<int, string>();
            var members = new Dictionary<int, List<int>>();
            foreach (int o in Dated(plan))
            {
                CorpusItemEnrichment e = plan.Enrich(o)!;
                if (e.ThreadKey == null)
                {
                    Assert.Null(e.ConversationIndex);
                    continue;
                }

                byte[] index = e.ConversationIndex!;
                Assert.Equal(0x01, index[0]);
                Assert.Equal(0, (index.Length - 22) % 5);
                string header = Convert.ToHexString(index, 0, 22);
                if (headers.TryGetValue(e.ThreadKey.Value, out string? known))
                {
                    Assert.Equal(known, header);
                }
                else
                {
                    headers[e.ThreadKey.Value] = header;
                }

                if (!members.TryGetValue(e.ThreadKey.Value, out List<int>? list))
                {
                    members[e.ThreadKey.Value] = list = new List<int>();
                }

                list.Add(o);
            }

            Assert.True(members.Count >= 3);
            Assert.Equal(headers.Count, headers.Values.Distinct().Count());
            foreach (List<int> thread in members.Values)
            {
                Assert.True(thread.Count >= 3);
                List<int> byDate = thread.OrderBy(o => plan.Describe(o).SentUtc).ToList();
                for (int i = 0; i < byDate.Count; i++)
                {
                    Assert.Equal(22 + (5 * i), plan.Enrich(byDate[i])!.ConversationIndex!.Length);
                    Assert.Equal(i == 0 ? false : true, plan.Describe(byDate[i]).Subject.Contains("] RE: ", StringComparison.Ordinal));
                }
            }
        }
    }

    // ================================================================ the bystander and the identity store

    [Fact]
    public void TheBystanderIsAFewHundredItems_EveryFolderInsideTheCensusIdentityBudget()
    {
        // The guard against lost mail walks a store item by item up to 5,000 items in a folder and 25,000 in all
        // (CensusIdentityPlan), and above that it only counts. It has to walk the bystander, and 500 is far below
        // both.
        CorpusPlan bystander = Bystander();
        int items = bystander.FixedItemCount!.Value;
        Assert.InRange(items, 200, 500);
        foreach (IGrouping<int, int> folder in Ordinals(bystander).GroupBy(o => bystander.Describe(o).FolderId))
        {
            Assert.InRange(folder.Count(), 1, 500);
        }
    }

    [Fact]
    public void TheBystanderHasAMailFolderWithPopulatedChildren_ForTheExcludeSubfoldersMeasurement()
    {
        // LiveFolderScopeTests.PrimaryStore_ExcludeSubfolders_NarrowsExactly_AndCostsNothing needs a folder of 5 to
        // 20,000 items with a child that holds items, in the first indexed store that is not the hub.
        CorpusPlan bystander = Bystander();
        var counts = Ordinals(bystander).GroupBy(o => bystander.Describe(o).FolderId).ToDictionary(g => g.Key, g => g.Count());
        CorpusPopulation population = bystander.Population!;
        IGrouping<int, CorpusPopulationFolder> byParent = population.Folders.GroupBy(f => f.ParentFolderId).First();
        Assert.InRange(counts[byParent.Key], 5, 20_000);
        Assert.Contains(byParent, child => counts.TryGetValue(child.FolderId, out int n) && n >= 1);
    }

    [Fact]
    public void TheIdentityPopulation_IsSmallAndAddressed()
    {
        CorpusPlan identity = Identity();
        Assert.InRange(identity.FixedItemCount!.Value, 3, 20);
        Assert.Empty(identity.Population!.Folders);
    }

    [Fact]
    public void EveryPopulationFolder_IsASyntheticIdUnderADefaultFolder_NamedWithTheCreatedPrefix()
    {
        foreach (CorpusPlan plan in new[] { Hub(), Bystander() })
        {
            foreach (CorpusPopulationFolder folder in plan.Population!.Folders)
            {
                Assert.True(folder.FolderId >= CorpusPopulation.SubfolderIdBase);
                Assert.StartsWith(CorpusManifest.CreatedFolderPrefix + "-", folder.Name, StringComparison.Ordinal);
                Assert.Equal(folder.Path, plan.FolderLabel(folder.FolderId));
                Assert.Equal(folder.FolderId, plan.Population.FolderIdOf(folder.ParentFolderId, folder.Name));
                Assert.Equal(folder.FolderId, CorpusFolderIds.ForCreatedFolder(folder.ParentFolderId, folder.Name, plan.Population));
            }
        }
    }

    [Fact]
    public void TheCorpusFolderPrefix_AndTheLiveTiersTestFolderPrefix_NeverMatchEachOther()
    {
        // LiveOutlookTestMailer.DeleteTestFolders deletes folders of the hub by its own prefix, and the population
        // has folders there too. So neither prefix may match a folder of the other.
        string corpus = CorpusManifest.CreatedFolderPrefix;
        string artifact = LiveOutlookTestMailer.TestFolderNamePrefix;
        Assert.DoesNotContain(artifact, corpus, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(corpus, artifact, StringComparison.OrdinalIgnoreCase);
    }

    // ================================================================ created folders without a manifest

    [Theory]
    [InlineData("OutlookAI-Corpus-Folder-Junk", 23)]
    [InlineData("OutlookAI-Corpus-Folder-5", 5)]
    [InlineData("OutlookAI-Corpus-Folder-Projects", 0)]
    [InlineData("OutlookAI-Corpus-Folder-1001", 0)]
    [InlineData("Something Else", 0)]
    public void AStandInUnderTheRoot_CountsUnderTheFolderItsNameSays(string name, int expected)
    {
        Assert.Equal(expected, CorpusFolderIds.ForCreatedFolder(null, name, null));
    }

    [Fact]
    public void AStandInName_RoundTrips()
    {
        foreach (int id in new[] { 3, 5, 6, 23 })
        {
            Assert.Equal(id, CorpusFolderIds.ForCreatedFolder(null, CorpusFolderIds.StandInName(id), null));
        }
    }

    [Fact]
    public void ASubfolderOnlyAPopulationCanName_IsZeroWithoutIt()
    {
        CorpusPopulationFolder folder = Hub().Population!.Folders[0];
        Assert.Equal(0, CorpusFolderIds.ForCreatedFolder(folder.ParentFolderId, folder.Name, null));
    }

    // ================================================================ the census, with subfolders

    [Fact]
    public void ACensusOfAPopulation_CountsItsSubfoldersByName_AndCatchesAnItemInTheWrongOne()
    {
        CorpusPlan hub = Hub();
        int count = hub.FixedItemCount!.Value;
        List<CorpusSighting> perfect = Ordinals(hub).Select(o => new CorpusSighting(o, hub.Describe(o).FolderId)).ToList();
        CorpusCensusReport clean = CorpusCensus.Compare(hub, count, perfect);
        (bool ok, string message) = CorpusCensus.Decide(clean);
        Assert.True(ok, message);
        Assert.Contains("Inbox/" + CorpusManifest.CreatedFolderPrefix + "-Notices=12/12", message, StringComparison.Ordinal);

        int notice = hub.Population!.SubjectOnlyProbe!.FolderId;
        List<CorpusSighting> moved = perfect.Select(s => s.FolderId == notice ? s with { FolderId = 6 } : s).ToList();
        CorpusCensusReport misplaced = CorpusCensus.Compare(hub, count, moved);
        Assert.Equal(12, misplaced.Misplaced);
        Assert.False(CorpusCensus.Decide(misplaced).Clean);
    }

    [Fact]
    public void ACensus_CountsTheUndatedKindsInTheirFolders_AndStillCatchesMailThatStrayedIntoDrafts()
    {
        // An item in Drafts means that Outlook filed it as a draft. Nothing is planned there: appointments, contacts
        // and tasks are each counted in their own folder.
        CorpusPlan hub = Hub(undated: true);
        int count = hub.FixedItemCount!.Value;
        List<CorpusSighting> perfect = Ordinals(hub).Select(o => new CorpusSighting(o, hub.Describe(o).FolderId)).ToList();
        CorpusCensusReport clean = CorpusCensus.Compare(hub, count, perfect);
        Assert.Equal(0, clean.StrayDrafts);
        (bool ok, string message) = CorpusCensus.Decide(clean);
        Assert.True(ok, message);
        Assert.DoesNotContain("Drafts=", message, StringComparison.Ordinal);
        Assert.Contains("Calendar=4/4", message, StringComparison.Ordinal);
        Assert.Contains("Contacts=4/4", message, StringComparison.Ordinal);
        Assert.Contains("Tasks=4/4", message, StringComparison.Ordinal);

        int mail = Dated(hub).First();
        CorpusCensusReport strayed = CorpusCensus.Compare(
            hub, count, perfect.Select(s => s.Ordinal == mail ? s with { FolderId = CorpusCensus.DraftsFolderId } : s));
        Assert.Equal(1, strayed.StrayDrafts);
        Assert.Contains("in DRAFTS", CorpusCensus.Decide(strayed).Message, StringComparison.Ordinal);

        // An undated item found anywhere but its own folder is misplaced, and not a stray draft.
        int appointment = Undated(hub).First(o => hub.Describe(o).Kind == CorpusItemKind.Appointment);
        CorpusCensusReport appointmentMoved = CorpusCensus.Compare(
            hub, count, perfect.Select(s => s.Ordinal == appointment ? s with { FolderId = 6 } : s));
        Assert.Equal(0, appointmentMoved.StrayDrafts);
        Assert.Equal(1, appointmentMoved.Misplaced);
        Assert.False(CorpusCensus.Decide(appointmentMoved).Clean);
    }

    [Fact]
    public void TheMeasurementCorpusCensus_StillCountsEveryDraftAsAStray()
    {
        // The measurement corpus plans nothing in Drafts either, so every item there is a stray.
        var plan = new CorpusPlan(new CorpusPlanOptions("vm-x", 7777, Anchor));
        List<CorpusSighting> sightings = Enumerable.Range(1, 40)
            .Select(o => new CorpusSighting(o, o <= 5 ? CorpusCensus.DraftsFolderId : plan.Describe(o).FolderId)).ToList();
        CorpusCensusReport report = CorpusCensus.Compare(plan, 40, sightings);
        Assert.Equal(5, report.StrayDrafts);
    }

    [Fact]
    public void ThePlanReport_CountsUndatedItems_AndLeavesThemOutOfEveryDateLine()
    {
        CorpusPlan hub = Hub(undated: true);
        CorpusPlanReport report = hub.Report(1, hub.FixedItemCount!.Value);
        Assert.Equal(12, report.UndatedItems);
        Assert.Equal(hub.FixedItemCount!.Value, report.ByFolderId.Values.Sum());
        Assert.Equal(Anchor.AddMinutes(-1), report.NewestReceivedUtc);
        Assert.True(report.OldestReceivedUtc > Anchor.AddDays(-400));
        Assert.Equal(Dated(hub).Count(), report.WithinDays[365]);
        Assert.Equal(Dated(hub).Count(o => !hub.Describe(o).IsRead), report.UnreadItems);

        using var output = new StringWriter(CultureInfo.InvariantCulture);
        CorpusCommands.WriteReport(hub, report, output);
        Assert.Contains("undated               : 12", output.ToString(), StringComparison.Ordinal);
        Assert.Contains("undated items         : appointment=4, contact=4, task=4", output.ToString(), StringComparison.Ordinal);

        // The measurement corpus has no undated items and no line about them.
        var corpus = new CorpusPlan(new CorpusPlanOptions("vm-x", 7777, Anchor));
        using var corpusOutput = new StringWriter(CultureInfo.InvariantCulture);
        CorpusCommands.WriteReport(corpus, corpus.Report(1, 200), corpusOutput);
        Assert.DoesNotContain("undated", corpusOutput.ToString(), StringComparison.Ordinal);

        // The hub as it is built has none, and its sheet says why. The identity store never has any, and its sheet
        // says just that.
        CorpusPlan built = Hub();
        using var builtOutput = new StringWriter(CultureInfo.InvariantCulture);
        CorpusCommands.WriteReport(built, built.Report(1, built.FixedItemCount!.Value), builtOutput);
        Assert.Equal(0, built.Report(1, built.FixedItemCount!.Value).UndatedItems);
        Assert.Contains("undated items         : none - switched off since 2026-10-03 (Q98 (a))", builtOutput.ToString(), StringComparison.Ordinal);
        using var identityOutput = new StringWriter(CultureInfo.InvariantCulture);
        CorpusCommands.WriteReport(Identity(), Identity().Report(1, 8), identityOutput);
        Assert.Contains("undated items         : none" + Environment.NewLine, identityOutput.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void Freshness_NeverCountsAnUndatedItemInAWindow()
    {
        CorpusPlan hub = Hub(undated: true);
        int count = hub.FixedItemCount!.Value;
        CorpusFreshnessReport atAnchor = CorpusFreshness.Evaluate(hub, count, TimeSpan.Zero, Anchor);
        Assert.Equal(Dated(hub).Count(), atAnchor.Windows.Single(w => w.Days == 365).PlannedCount);

        // Long after the anchor every period is empty. The undated items do not fill one.
        CorpusFreshnessReport later = CorpusFreshness.Evaluate(hub, count, TimeSpan.Zero, Anchor.AddYears(3));
        Assert.All(later.Windows, w => Assert.Equal(0, w.StillInWindow));
    }

    [Fact]
    public void AScanOfAPopulationWithUndatedItems_WalksTheirFolders_WithDeletedItemsStillLast()
    {
        // The measurement corpus: to ask a data file for a default folder that it lacks can make that folder, so a
        // scan asks for none that the corpus does not use.
        Assert.Equal(new[] { 16, 6, 5, 23, 4, 3 }, ComCorpusMailbox.ScanFolderIdsFor(null));
        Assert.Equal(new[] { 16, 6, 5, 23, 4, 3 }, ComCorpusMailbox.ScanFolderIdsFor(Array.Empty<int>()));

        IReadOnlyList<int> hub = ComCorpusMailbox.ScanFolderIdsFor(Hub(undated: true).Population!.UndatedFolderIds);
        Assert.Equal(new[] { 16, 6, 5, 23, 4, 9, 10, 13, 3 }, hub);
        Assert.Equal(hub.Count, hub.Distinct().Count());
        Assert.Equal(new[] { 9, 10, 13 }, Bystander(undated: true).Population!.UndatedFolderIds);
        Assert.Empty(Identity().Population!.UndatedFolderIds);

        // A population that is built without them scans the same folders as the corpus, and asks for no Calendar,
        // Contacts or Tasks.
        Assert.Equal(new[] { 16, 6, 5, 23, 4, 3 }, ComCorpusMailbox.ScanFolderIdsFor(Hub().Population!.UndatedFolderIds));
        Assert.Empty(Bystander().Population!.UndatedFolderIds);
    }

    [Fact]
    public void TheDraftKind_IsGone_AndItsValueIsNotReused()
    {
        // There is no draft kind. Outlook files an unsent draft in the Drafts of the profile's default store at its
        // first save, and a population is never built there. The value 1 stands for that kind in older manifests, so
        // no other kind may take it.
        Assert.Equal(new[] { "Mail", "Appointment", "Contact", "Task" }, Enum.GetNames<CorpusItemKind>());
        Assert.False(Enum.IsDefined(typeof(CorpusItemKind), 1));
        Assert.Null(CorpusItemKinds.UndatedKindOfFolder(CorpusCensus.DraftsFolderId));
    }

    [Theory]
    [InlineData(CorpusItemKind.Appointment, 9, 1, "IPM.Appointment")]
    [InlineData(CorpusItemKind.Contact, 10, 2, "IPM.Contact")]
    [InlineData(CorpusItemKind.Task, 13, 3, "IPM.Task")]
    public void EachUndatedKind_HasItsFolder_ItsItemType_AndItsMessageClass(CorpusItemKind kind, int folder, int olType, string messageClass)
    {
        Assert.Equal(folder, CorpusItemKinds.FolderIdOf(kind));
        Assert.Equal(olType, CorpusItemKinds.OlItemTypeOf(kind));
        Assert.Equal(messageClass, CorpusItemKinds.MessageClassOf(kind));
        Assert.Equal(kind, CorpusItemKinds.UndatedKindOfFolder(folder));
        Assert.True(CorpusItemKinds.IsUndated(kind));
    }

    [Fact]
    public void Mail_IsTheOneDatedKind_AndHasNoFolderOfItsOwn()
    {
        Assert.False(CorpusItemKinds.IsUndated(CorpusItemKind.Mail));
        Assert.Throws<ArgumentOutOfRangeException>(() => CorpusItemKinds.FolderIdOf(CorpusItemKind.Mail));
        Assert.Null(CorpusItemKinds.UndatedKindOfFolder(6));
        Assert.Equal(CorpusItemKind.Mail, new CorpusPlan(new CorpusPlanOptions("vm-x", 7777, Anchor)).Describe(1).Kind);
    }

    [Theory]
    [InlineData("IPM.Note", "IPM.Note", true)]
    [InlineData("ipm.note", "IPM.Note", true)]
    [InlineData("IPM.Note.Draft", "IPM.Note", true)]
    [InlineData("IPM.Notes", "IPM.Note", false)]
    [InlineData("IPM.Appointment", "IPM.Note", false)]
    [InlineData(null, "IPM.Task", false)]
    public void AMessageClass_MatchesItsOwnClassAndItsSubclasses_Only(string? actual, string expected, bool matches)
    {
        Assert.Equal(matches, CorpusMessageFlags.ClassMatches(actual, expected));
    }

    // ================================================================ the read-back and the probe

    private static List<CorpusEnrichmentObservation> PerfectReadBack(CorpusPlan plan, Func<int, string?>? conversationId = null)
        => Ordinals(plan).Select(o =>
        {
            CorpusItemEnrichment? e = plan.Enrich(o);
            if (e == null)
            {
                // An undated item reads back as its own kind, with no delivery time.
                CorpusItemKind kind = plan.Describe(o).Kind;
                return new CorpusEnrichmentObservation(
                    o, null, null, null, null, null, null, null,
                    CorpusItemKinds.MessageClassOf(kind),
                    false);
            }

            return new CorpusEnrichmentObservation(
                o,
                e.Sender.Address,
                e.Sender.Name,
                e.Recipients.Select(r => new CorpusObservedRecipient(r.Person.Address, (int)r.Kind)).ToList(),
                e.Attachments.Select(a => a.FileName).ToList(),
                e.ConversationIndexHex,
                conversationId == null
                    ? (e.ThreadKey == null ? null : "CONV" + e.ThreadKey.Value.ToString(CultureInfo.InvariantCulture))
                    : conversationId(o));
        }).ToList();

    [Fact]
    public void AReadBackOfEveryPlannedWrite_IsClean()
    {
        CorpusPlan hub = Hub();
        CorpusEnrichmentReport report = CorpusEnrichmentCheck.Compare(hub, hub.FixedItemCount!.Value, PerfectReadBack(hub));
        (bool clean, string message) = CorpusEnrichmentCheck.Decide(report);
        Assert.True(clean, message);
        Assert.Equal(4, report.Threads);
        Assert.Equal(4, report.ThreadsGroupedByStore);
    }

    [Fact]
    public void AReadBackCatchesAMissingSender_AWrongRecipient_AndALostAttachment()
    {
        CorpusPlan hub = Hub();
        List<CorpusEnrichmentObservation> seen = PerfectReadBack(hub);
        int withAttachment = Dated(hub).First(o => hub.Enrich(o)!.Attachments.Count > 0);
        seen[0] = seen[0] with { SenderAddress = null };
        seen[1] = seen[1] with { Recipients = new[] { new CorpusObservedRecipient("someone@else.invalid", 1) } };
        seen[withAttachment - 1] = seen[withAttachment - 1] with { AttachmentNames = Array.Empty<string>() };

        CorpusEnrichmentReport report = CorpusEnrichmentCheck.Compare(hub, hub.FixedItemCount!.Value, seen);
        Assert.Equal(1, report.SenderMismatches);
        Assert.Equal(1, report.RecipientMismatches);
        Assert.Equal(1, report.AttachmentMismatches);
        (bool clean, string message) = CorpusEnrichmentCheck.Decide(report);
        Assert.False(clean);
        Assert.Contains("SENDER", message, StringComparison.Ordinal);
    }

    [Fact]
    public void AConversationTheStoreSplit_IsAFault_AndOneItCouldNotName_IsReportedNotFailed()
    {
        CorpusPlan hub = Hub();
        int firstThreadMember = Dated(hub).First(o => hub.Enrich(o)!.ThreadKey == 0);

        List<CorpusEnrichmentObservation> split = PerfectReadBack(hub, o =>
            hub.Enrich(o)?.ThreadKey is int t ? (o == firstThreadMember ? "OTHER" : "CONV" + t) : null);
        (bool splitClean, string splitMessage) =
            CorpusEnrichmentCheck.Decide(CorpusEnrichmentCheck.Compare(hub, hub.FixedItemCount!.Value, split));
        Assert.False(splitClean);
        Assert.Contains("DIFFERENT conversation ids", splitMessage, StringComparison.Ordinal);

        List<CorpusEnrichmentObservation> unnamed = PerfectReadBack(hub, _ => null);
        (bool unnamedClean, string unnamedMessage) =
            CorpusEnrichmentCheck.Decide(CorpusEnrichmentCheck.Compare(hub, hub.FixedItemCount!.Value, unnamed));
        Assert.True(unnamedClean);
        Assert.Contains("NOT ESTABLISHED", unnamedMessage, StringComparison.Ordinal);

        List<CorpusEnrichmentObservation> merged = PerfectReadBack(hub, o => hub.Enrich(o)?.ThreadKey == null ? null : "SAME");
        CorpusEnrichmentReport mergedReport = CorpusEnrichmentCheck.Compare(hub, hub.FixedItemCount!.Value, merged);
        Assert.Equal(3, mergedReport.ThreadsSharingAnId);
        Assert.False(CorpusEnrichmentCheck.Decide(mergedReport).Clean);
    }

    [Fact]
    public void TheEnrichmentProbe_RefusesAPopulationUnlessEveryWriteLanded()
    {
        Assert.True(CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(true, true, true, true, "C", null)).Proceed);

        (bool proceed, string message) =
            CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(true, true, true, true, null, null));
        Assert.True(proceed);
        Assert.Contains("not established", message, StringComparison.OrdinalIgnoreCase);

        Assert.False(CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(false, true, true, true, "C", null)).Proceed);
        Assert.False(CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(true, false, true, true, "C", null)).Proceed);
        Assert.False(CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(true, true, false, true, "C", null)).Proceed);
        Assert.False(CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(true, true, true, false, "C", null)).Proceed);
        (bool failed, string error) = CorpusEnrichmentFidelity.Decide(new CorpusEnrichmentProbe(true, true, true, true, "C", "boom"));
        Assert.False(failed);
        Assert.Contains("boom", error, StringComparison.Ordinal);
    }

    [Fact]
    public void AReadBack_CatchesAnUndatedItemOfTheWrongKind_ADatedOne_AndOneItCouldNotDate()
    {
        CorpusPlan hub = Hub(undated: true);
        int count = hub.FixedItemCount!.Value;
        List<CorpusEnrichmentObservation> seen = PerfectReadBack(hub);
        CorpusEnrichmentReport perfect = CorpusEnrichmentCheck.Compare(hub, count, seen);
        Assert.Equal(12, perfect.UndatedPlanned);
        (bool cleanPerfect, string perfectMessage) = CorpusEnrichmentCheck.Decide(perfect);
        Assert.True(cleanPerfect, perfectMessage);
        Assert.Contains("12 of them UNDATED", perfectMessage, StringComparison.Ordinal);

        int appointment = Undated(hub).First(o => hub.Describe(o).Kind == CorpusItemKind.Appointment);
        int task = Undated(hub).First(o => hub.Describe(o).Kind == CorpusItemKind.Task);
        int contact = Undated(hub).First(o => hub.Describe(o).Kind == CorpusItemKind.Contact);
        seen[appointment - 1] = seen[appointment - 1] with { MessageClass = "IPM.Note" };
        seen[task - 1] = seen[task - 1] with { HasDeliveryTime = true };
        seen[contact - 1] = seen[contact - 1] with { HasDeliveryTime = null };

        CorpusEnrichmentReport report = CorpusEnrichmentCheck.Compare(hub, count, seen);
        Assert.Equal(1, report.UndatedClassMismatches);
        Assert.Equal(1, report.UndatedCarryingADate);
        Assert.Equal(1, report.UndatedDateUnestablished);
        (bool clean, string message) = CorpusEnrichmentCheck.Decide(report);
        Assert.False(clean);
        Assert.Contains("CARRYING a delivery time", message, StringComparison.Ordinal);
        Assert.Contains("message class", message, StringComparison.Ordinal);
    }

    [Fact]
    public void TheUndatedProbe_RefusesUnlessEveryKindLandedInTheTargetStoreTaggedAndUndated()
    {
        IReadOnlyList<CorpusItemKind> kinds = CorpusItemKinds.Undated;
        List<CorpusUndatedProbe> good = kinds.Select(k => new CorpusUndatedProbe(k, true, true, true, true, true, true, null)).ToList();
        (bool proceed, string message) = CorpusUndatedFidelity.Decide(kinds, good);
        Assert.True(proceed, message);

        foreach (Func<CorpusUndatedProbe, CorpusUndatedProbe> spoil in new Func<CorpusUndatedProbe, CorpusUndatedProbe>[]
        {
            p => p with { FolderReachable = false },
            p => p with { InTheFolder = false },
            p => p with { SubjectTagParses = false },
            p => p with { HasNoDeliveryTime = false },
            p => p with { ClassMatches = false },
            p => p with { InTheTargetStore = false },
            p => p with { Error = "boom" },
        })
        {
            foreach (CorpusItemKind kind in kinds)
            {
                List<CorpusUndatedProbe> bad = good.Select(p => p.Kind == kind ? spoil(p) : p).ToList();
                (bool refused, string why) = CorpusUndatedFidelity.Decide(kinds, bad);
                Assert.False(refused);
                Assert.Contains(kind.ToString().ToUpperInvariant(), why, StringComparison.Ordinal);
            }
        }

        // A kind the probe never reached is a refusal, not a pass; a population with no undated kind probes nothing.
        Assert.False(CorpusUndatedFidelity.Decide(kinds, good.Skip(1).ToList()).Proceed);
        Assert.True(CorpusUndatedFidelity.Decide(Array.Empty<CorpusItemKind>(), Array.Empty<CorpusUndatedProbe>()).Proceed);
    }

    // ================================================================ is the population in the index yet

    private static List<CorpusIndexedRow> PerfectIndex(CorpusPlan plan)
        => Ordinals(plan).Select(o => new CorpusIndexedRow(o, plan.Describe(o).IsUndated ? null : plan.Describe(o).ReceivedUtc)).ToList();

    [Fact]
    public void IndexCoverage_IsCompleteOnlyWhenEveryOrdinalHasARow()
    {
        // The hub as it is built plans no undated row. With its undated items it plans twelve, below.
        CorpusPlan built = Hub();
        CorpusIndexCoverageReport builtAll = CorpusIndexCoverage.Compare(built, 56, PerfectIndex(built), null);
        Assert.True(CorpusIndexCoverage.Decide(builtAll).Complete);
        Assert.Equal(0, builtAll.UndatedPlanned);

        CorpusPlan hub = Hub(undated: true);
        int count = hub.FixedItemCount!.Value;
        CorpusIndexCoverageReport all = CorpusIndexCoverage.Compare(hub, count, PerfectIndex(hub), null);
        (bool complete, string message) = CorpusIndexCoverage.Decide(all);
        Assert.True(complete, message);
        Assert.Equal(count, all.Indexed);
        Assert.Equal(12, all.UndatedPlanned);
        Assert.Equal(0, all.DatedMismatched);
        Assert.Equal(Anchor.AddMinutes(-1), all.NewestIndexedUtc);
        Assert.Equal(all.NewestPlannedUtc, all.NewestIndexedUtc);

        CorpusIndexCoverageReport partial = CorpusIndexCoverage.Compare(hub, count, PerfectIndex(hub).Where(r => r.Ordinal % 10 != 0), null);
        (bool done, string notYet) = CorpusIndexCoverage.Decide(partial);
        Assert.False(done);
        Assert.Equal(Enumerable.Range(1, count).Where(o => o % 10 == 0), partial.Missing);
        Assert.Contains("NOT YET", notYet, StringComparison.Ordinal);

        // Rows of another corpus id never reach this: the command keeps only subjects that parse as this population's.
        Assert.False(CorpusIndexCoverage.Decide(CorpusIndexCoverage.Compare(hub, count, Array.Empty<CorpusIndexedRow>(), null)).Complete);
    }

    [Fact]
    public void IndexCoverage_ReportsAUtcOffsetShift_AndAnUndatedItemTheIndexDated_WithoutFailingOnThem()
    {
        // The dates are the staleness test's to judge; this only says when the index is ready.
        CorpusPlan hub = Hub(undated: true);
        int count = hub.FixedItemCount!.Value;
        List<CorpusIndexedRow> shifted = PerfectIndex(hub)
            .Select(r => r.DateReceivedUtc == null ? r : r with { DateReceivedUtc = r.DateReceivedUtc.Value.AddHours(2) })
            .ToList();
        int appointment = Undated(hub).First(o => hub.Describe(o).Kind == CorpusItemKind.Appointment);
        shifted[appointment - 1] = shifted[appointment - 1] with { DateReceivedUtc = Anchor };

        CorpusIndexCoverageReport report = CorpusIndexCoverage.Compare(hub, count, shifted, null);
        Assert.Equal(Dated(hub).Count(), report.DatedMismatched);
        Assert.Equal(7200, report.ModalMismatchSeconds);
        Assert.Equal(1, report.UndatedIndexedWithADate);
        (bool complete, string message) = CorpusIndexCoverage.Decide(report);
        Assert.True(complete, message);
        Assert.Contains("7200 s", message, StringComparison.Ordinal);
        Assert.Contains("UNDATED", message, StringComparison.Ordinal);
    }

    [Fact]
    [Trait("TimeZone", "Machine")]
    public void CorpusIndexed_RefusesTheMeasurementCorpus()
    {
        // Waiting for the index is for a population, whose size is fixed. The measurement corpus has corpus-verify.
        CorpusOptions corpus = CorpusOptions.Parse(new[] { "--corpus-id", "vm-x", "--seed", "1", "--anchor", "2026-09-24", "--count", "10" });
        using var output = new StringWriter(CultureInfo.InvariantCulture);
        ArgumentException refused = Assert.Throws<ArgumentException>(() => CorpusCommands.RunIndexed(corpus, output));
        Assert.Contains("--population", refused.Message, StringComparison.Ordinal);

        CorpusOptions waiting = CorpusOptions.Parse(new[] { "--population", "hub", "--store", HubStore, "--corpus-id", "hub-x", "--seed", "1", "--anchor", "2026-09-24", "--wait-seconds", "900" });
        Assert.Equal(900, waiting.WaitSeconds);
    }

    // ================================================================ the attachment bytes

    [Fact]
    public void APopulationPng_IsAValidPngADecoderWouldAccept()
    {
        CorpusAttachment png = Dated(Hub()).SelectMany(o => Hub().Enrich(o)!.Attachments).First(a => a.Kind == CorpusAttachmentKind.Png);
        byte[] bytes = png.Content;
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, bytes[..8]);

        int offset = 8;
        var types = new List<string>();
        byte[]? idat = null;
        while (offset < bytes.Length)
        {
            int length = (bytes[offset] << 24) | (bytes[offset + 1] << 16) | (bytes[offset + 2] << 8) | bytes[offset + 3];
            string type = Encoding.ASCII.GetString(bytes, offset + 4, 4);
            byte[] typeAndData = bytes[(offset + 4)..(offset + 8 + length)];
            uint crc = (uint)((bytes[offset + 8 + length] << 24) | (bytes[offset + 9 + length] << 16)
                | (bytes[offset + 10 + length] << 8) | bytes[offset + 11 + length]);
            Assert.Equal(CorpusAttachmentContent.Crc32(typeAndData), crc);
            if (type == "IDAT")
            {
                idat = typeAndData[4..];
            }

            types.Add(type);
            offset += 12 + length;
        }

        Assert.Equal(new[] { "IHDR", "IDAT", "IEND" }, types);

        // The pixel data inflates - through the framework's own decoder - to 16 scanlines of 49 bytes.
        using var inflated = new MemoryStream();
        using (var zlib = new System.IO.Compression.ZLibStream(new MemoryStream(idat!), System.IO.Compression.CompressionMode.Decompress))
        {
            zlib.CopyTo(inflated);
        }

        Assert.Equal(16 * 49, inflated.Length);
    }

    [Fact]
    public void TheChecksums_MatchTheirPublishedTestVectors()
    {
        Assert.Equal(0xCBF43926u, CorpusAttachmentContent.Crc32(Encoding.ASCII.GetBytes("123456789")));
        Assert.Equal(0x11E60398u, CorpusAttachmentContent.Adler32(Encoding.ASCII.GetBytes("Wikipedia")));
    }

    [Fact]
    public void TextAttachments_AreAsciiWithCrlfLineEnds()
    {
        foreach (CorpusAttachment a in Dated(Hub()).SelectMany(o => Hub().Enrich(o)!.Attachments).Where(a => a.Kind != CorpusAttachmentKind.Png))
        {
            string text = a.Text!;
            Assert.EndsWith("\r\n", text, StringComparison.Ordinal);
            Assert.DoesNotContain("\n", text.Replace("\r\n", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal);
            if (a.Kind == CorpusAttachmentKind.Calendar)
            {
                Assert.StartsWith("BEGIN:VCALENDAR\r\n", text, StringComparison.Ordinal);
                Assert.EndsWith("END:VCALENDAR\r\n", text, StringComparison.Ordinal);
            }
        }
    }

    // ================================================================ the command line

    [Fact]
    public void ThePopulationOption_ParsesAndNeedsTheStoreItIsFor()
    {
        CorpusOptions options = CorpusOptions.Parse(new[]
        {
            "--population", "Hub", "--corpus-id", "hub-x", "--seed", "1", "--anchor", "2026-09-24",
        });
        Assert.Equal(CorpusPopulationKind.Hub, options.Population);
        ArgumentException noStore = Assert.Throws<ArgumentException>(() => options.ToPlanOptions());
        Assert.Contains("--store", noStore.Message, StringComparison.Ordinal);

        Assert.Throws<ArgumentException>(() => CorpusOptions.Parse(new[] { "--population", "archive" }));
    }

    [Fact]
    public void APopulationFixesItsOwnCount_AndRefusesADifferentOne()
    {
        string[] args = { "--population", "hub", "--store", HubStore, "--corpus-id", "hub-x", "--seed", "1", "--anchor", "2026-09-24" };
        CorpusOptions options = CorpusOptions.Parse(args);
        var plan = new CorpusPlan(options.ToPlanOptions());
        Assert.Equal(plan.FixedItemCount, CorpusCommands.EffectiveCount(options, plan));

        CorpusOptions exact = CorpusOptions.Parse(args.Concat(new[] { "--count", plan.FixedItemCount!.Value.ToString(CultureInfo.InvariantCulture) }));
        Assert.Equal(plan.FixedItemCount, CorpusCommands.EffectiveCount(exact, plan));

        CorpusOptions wrong = CorpusOptions.Parse(args.Concat(new[] { "--count", "20000" }));
        Assert.Throws<ArgumentException>(() => CorpusCommands.EffectiveCount(wrong, plan));

        CorpusOptions corpus = CorpusOptions.Parse(new[] { "--corpus-id", "vm-x", "--seed", "1", "--anchor", "2026-09-24" });
        Assert.Throws<ArgumentException>(() => CorpusCommands.EffectiveCount(corpus, new CorpusPlan(corpus.ToPlanOptions())));
    }

    [Fact]
    public void ThePlanSheetOfAHubPopulation_NamesTheSettingsValuesTheGuestMustCarry()
    {
        CorpusPlan hub = Hub();
        using var output = new StringWriter(CultureInfo.InvariantCulture);
        CorpusCommands.WriteReport(hub, hub.Report(1, hub.FixedItemCount!.Value), output);
        string sheet = output.ToString();
        Assert.Contains("population            : hub v" + CorpusPopulation.Version, sheet, StringComparison.Ordinal);
        Assert.Contains("probe term            : " + CorpusPopulation.ProbeTerm, sheet, StringComparison.Ordinal);
        Assert.Contains("subjectTerm=" + CorpusPopulation.SubjectOnlyTerm, sheet, StringComparison.Ordinal);
        Assert.Contains("senderFragment=" + CorpusPopulation.SubjectOnlySenderFragment, sheet, StringComparison.Ordinal);
    }
}
