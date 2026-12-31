// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.CompilerServices;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The product members a <c>Writes=Nothing</c> live test may call - each one CHECKED, not trusted:
/// <see cref="WritePathAnalyzer"/> stops its walk at the product boundary and asks this list, and
/// <c>ReadOnlyLiveTestTests.EveryListedProductMember_ReachesNoWriteInsideTheProduct</c> walks INSIDE the
/// product from every entry here and fails if any of them can reach an audit-log append (the product
/// audits every write it makes), a late-bound COM mutation, a registry write or a file written, moved or
/// deleted.
/// <para>
/// <b>Two kinds of entry.</b> A whole TYPE, for pure data and pure functions - request and result
/// shapes, value objects, parsers, planners. And a single MEMBER (every overload of that name) of a type
/// that can also write, such as <c>MailService</c> or <c>OutlookComSession</c>. Starting or attaching to
/// Outlook counts as a read: it changes no data, and these tests have always been allowed to do it
/// (S7/D17). A member a <c>Writes=Nothing</c> test reaches that is on neither list is a finding - a write,
/// or a read nobody has listed yet; adding it here is a claim about product code, so it says why, and the
/// in-product walk checks the claim.
/// </para>
/// </summary>
internal static class ReadOnlyProductApi
{
    private const string Data = "a data shape or pure function: no member can reach Outlook, the index or the disk";

    /// <summary>Product types every member of which changes nothing.</summary>
    internal static readonly IReadOnlyDictionary<string, string> Types = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        // Snapshots handed back by the COM layer, COM-free once returned.
        ["OutlookAI.Core.Com.ComFolderInfo"] = Data,
        ["OutlookAI.Core.Com.ComFolderTree"] = Data,
        ["OutlookAI.Core.Com.ComMailCandidate"] = Data,
        ["OutlookAI.Core.Com.ComMailMarks"] = Data,
        ["OutlookAI.Core.Com.SameMail"] = Data,
        ["OutlookAI.Core.Com.ComOpenResult"] = Data,
        ["OutlookAI.Core.Com.ComStoreDetail"] = Data,
        ["OutlookAI.Core.Com.ComStoreInfo"] = Data,
        // Read by the Exchange VM's test-account guards (2026-10-08) to judge an item before a write.
        ["OutlookAI.Core.Com.ComItemDetail"] = Data,
        ["OutlookAI.Core.AddIn.ComRecipientInfo"] = Data,
        ["OutlookAI.Core.Com.ComSendableDraftState"] = Data,
        ["OutlookAI.Core.Com.ComContactFolders"] = Data,
        ["OutlookAI.Core.Com.ComContactFolder"] = Data,
        ["OutlookAI.Core.Com.ComNotRead"] = Data,
        ["OutlookAI.Core.Com.ComContactRows"] = Data,
        ["OutlookAI.Core.Com.ComContactRow"] = Data,
        ["OutlookAI.Core.Com.ComContact"] = Data,
        ["OutlookAI.Core.Contacts.ContactFields"] = Data,
        ["OutlookAI.Core.Contacts.ContactField"] = Data,
        ["OutlookAI.Core.Com.ComDraftInfo"] = Data,
        ["OutlookAI.Core.Com.ComTableDateKindProbe"] = Data,
        ["OutlookAI.Core.Com.ComTableSortAttempt"] = Data,
        ["OutlookAI.Core.Com.ComTableSortProbe"] = Data,
        ["OutlookAI.Core.Com.ComWalkedItem"] = Data,
        ["OutlookAI.Core.Com.ComSweepResult"] = Data,
        ["OutlookAI.Core.Com.ComMailBrief"] = Data,
        ["OutlookAI.Core.Com.ComSearchFields"] = Data,
        ["OutlookAI.Core.Com.HitLocationResult"] = Data,
        ["OutlookAI.Core.Com.LocateFailureAdvice"] = Data,

        // The non-creating special-folder resolver (Q84): reads a store's folder ids, never creates one.
        ["OutlookAI.Core.Com.SpecialFolders"] = "the Q84 non-creating resolver: reads a store's default-folder ids and never creates a folder",
        // The shared COM plumbing the live helpers call since S5b (the survey's A05 and T14): starting or attaching to
        // Outlook counts as a read (S7/D17), and releasing a COM reference changes no data.
        ["OutlookAI.Core.Com.OutlookAutomation"] = "starts or attaches to Outlook and finds a store by its name; it changes no data",
        // The one walk over Outlook's store list (question 243 (b), 2026-11-30), which the find-by-name above and the live
        // mailer's identity reading walk with: it fetches each store, keeps what one that would not open answered, and
        // releases what it fetched.
        ["OutlookAI.Core.Com.StoreWalker"] = "walks Outlook's store list: fetches each store and releases it; it changes no data",
        ["OutlookAI.Core.Com.StoreSlot"] = "one position of a store walk: the store, or what it answered when it would not open",
        ["OutlookAI.Core.Com.IStoreList"] = "reads Outlook's store list: its count and the store at a position",
        ["OutlookAI.Core.Com.ComStoreList"] = "reads Outlook's store list: its count and the store at a position",
        ["OutlookAI.Core.Com.StoreOpenFailures"] = Data,
        ["OutlookAI.Core.Com.ComSpecialFolderStore"] = "the resolver's view of one store: reads its type and its folder ids",

        // The Windows Search tier: SELECT statements against the system index, and the shapes around them.
        ["OutlookAI.Core.IndexSearch.IndexSearchService"] = "queries the Windows Search index with SELECT statements; it cannot write anything",
        ["OutlookAI.Core.IndexSearch.IndexClientFactory"] = "opens an index connection (OLE DB or ADO) for SELECT statements",
        ["OutlookAI.Core.IndexSearch.WorkingIndexClient"] = "asks the index with SELECT statements over the way in that answers, OLE DB or ADO",
        ["OutlookAI.Core.IndexSearch.IIndexClient"] = "runs a SELECT statement against the index",
        ["OutlookAI.Core.IndexSearch.Arrivals"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexFolderCount"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexFolderRow"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexHit"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexQuery"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexRowFilter"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexRowMapper"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexSearchResult"] = Data,
        ["OutlookAI.Core.IndexSearch.IndexStalenessReport"] = Data,
        ["OutlookAI.Core.IndexSearch.SearchWords"] = Data,
        ["OutlookAI.Core.IndexSearch.StoreIndexMatcher"] = Data,
        ["OutlookAI.Core.IndexSearch.StoreScopeInfo"] = Data,
        ["OutlookAI.Core.IndexSearch.WsSqlBuilder"] = Data,
        ["OutlookAI.Core.Mapi.MapiItemUrl"] = Data,
        ["OutlookAI.Core.Mapi.OutlookIds"] = Data,
        ["OutlookAI.Core.Mapi.StoreIdParts"] = Data,
        ["OutlookAI.Core.Com.ComFolderDetail"] = Data,
        ["OutlookAI.Core.Com.ComStoreRoot"] = Data,
        ["OutlookAI.Core.Services.FindFolderOutcome"] = Data,
        ["OutlookAI.Core.Services.FolderCandidateView"] = Data,

        // The service layer's request and result shapes.
        ["OutlookAI.Core.Services.AccountView"] = Data,
        ["OutlookAI.Core.Services.AccountsOutcome"] = Data,
        ["OutlookAI.Core.Services.AuditHealthView"] = Data,
        ["OutlookAI.Core.Services.FolderScopeResolution"] = Data,
        ["OutlookAI.Core.Services.FolderScopeResolver"] = Data,
        ["OutlookAI.Core.Services.FolderView"] = Data,
        ["OutlookAI.Core.Services.FoldersOutcome"] = Data,
        ["OutlookAI.Core.Services.HealthOutcome"] = Data,
        ["OutlookAI.Core.Services.HitSummary"] = Data,
        ["OutlookAI.Core.Services.IndexHealthView"] = Data,
        ["OutlookAI.Core.Services.IndexTierInfo"] = Data,
        ["OutlookAI.Core.Services.OutlookHealthView"] = Data,
        ["OutlookAI.Core.Services.ReadOutcome"] = Data,
        ["OutlookAI.Core.Services.SearchOutcome"] = Data,
        ["OutlookAI.Core.Services.SearchRequest"] = Data,
        ["OutlookAI.Core.Services.SearchScopeInfo"] = Data,
        ["OutlookAI.Core.Services.StoreFoldersView"] = Data,
        ["OutlookAI.Core.Services.StoreStaleness"] = Data,
        ["OutlookAI.Core.Services.StoreView"] = Data,
        ["OutlookAI.Core.Services.SweepInfo"] = Data,
        ["OutlookAI.Core.Services.ThreadLiveInfo"] = Data,
        ["OutlookAI.Core.Services.ThreadOutcome"] = Data,
        ["OutlookAI.Core.Services.TuningHealthView"] = Data,

        // The search check's verdicts (question 260), as outlook_health reports them.
        ["OutlookAI.Core.SearchCheck.SearchCheckView"] = Data,
        ["OutlookAI.Core.SearchCheck.WindowsSearchView"] = Data,
        ["OutlookAI.Core.SearchCheck.MailboxCheckView"] = Data,
        ["OutlookAI.Core.SearchCheck.FolderCheckView"] = Data,
        ["OutlookAI.Core.SearchCheck.MissingMailsView"] = Data,
        ["OutlookAI.Core.SearchCheck.MissingMailView"] = Data,
        ["OutlookAI.Core.SearchCheck.SearchCheckScope"] = Data,
        ["OutlookAI.Core.SearchCheck.NewMailRead"] = Data,

        // Why a search or a thread was refused, and its words (question 260): what every live search reads before it asks again.
        ["OutlookAI.Core.SearchCheck.SearchRefusedException"] = Data,
        ["OutlookAI.Core.SearchCheck.SearchRefusal"] = Data,
        ["OutlookAI.Core.SearchCheck.SearchRefusalTexts"] = Data,

        // How many items a folder has, in Outlook and on its server, as the search check counts them.
        ["OutlookAI.Core.Com.ComFolderCounts"] = Data,
        ["OutlookAI.Core.Com.ComFolderCount"] = Data,
        ["OutlookAI.Core.Com.ComMailboxToCount"] = Data,
        ["OutlookAI.Core.Com.SweptStore"] = Data,
        ["OutlookAI.Core.Com.StoreTwins"] = Data,
        ["OutlookAI.Core.Mapi.DefaultFolder"] = Data,
        ["OutlookAI.Core.Mapi.DefaultFolders"] = "reads which folders a mailbox names as its default ones, with their names and numbers of items; makes none",
        ["OutlookAI.Core.Com.ComServerFolders"] = Data,
        ["OutlookAI.Core.Com.ComServerFolder"] = Data,
        ["OutlookAI.Core.Mapi.MailboxTable"] = Data,
        ["OutlookAI.Core.Mapi.MailboxTables"] = "reads the folders of a mailbox from its own table; opens no item and writes nothing",
        ["OutlookAI.Core.Mapi.TableFolder"] = Data,
        ["OutlookAI.Core.Mapi.MapiRows"] = "reads the rows of a MAPI table and the properties of a MAPI object, and frees what MAPI gave",
        ["OutlookAI.Core.Mapi.MapiSpecialFolderStore"] = "the resolver's view of one store opened through MAPI: reads its folder ids",

        // The corpus freshness check the Phase-1 fixture runs (LiveCorpusFreshness): parses a manifest
        // file and plans against it. Planning only - the corpus tool's write commands live elsewhere.
        ["OutlookAI.RemediationTools.CorpusFreshness"] = Data,
        ["OutlookAI.RemediationTools.CorpusMailboxOwner"] = Data,
        ["OutlookAI.RemediationTools.CorpusManifest"] = "parses and formats a manifest the caller read; writes nothing",
        ["OutlookAI.RemediationTools.CorpusManifestHeader"] = Data,
        ["OutlookAI.RemediationTools.CorpusPlan"] = "plans a corpus in memory; builds nothing",
        ["OutlookAI.RemediationTools.CorpusPlanOptions"] = Data,
        ["OutlookAI.RemediationTools.CorpusPlanReport"] = Data,
        ["OutlookAI.RemediationTools.CorpusDefaultFolders"] =
            "finds a store's default folders, Contacts and the Calendar among them, and never creates one (Q84)",
    };

    /// <summary>Single product members (every overload of the name) that change nothing.</summary>
    internal static readonly IReadOnlyDictionary<string, string> Members = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["OutlookAI.Core.Com.OutlookComSession.Connect"] = "attaches to Outlook, starting it headless if it is not running (S7/D17)",
        ["OutlookAI.Core.Com.OutlookComSession.Dispose"] = "releases COM references; closes only the invisible pin Explorer this session itself opened (D49)",
        ["OutlookAI.Core.Com.ComGateway.GetOrConnect"] = "hands out the session it holds, or attaches to Outlook as Connect does when that one is dead",
        ["OutlookAI.Core.Com.ComGateway.Dispose"] = "disposes the session it holds",
        ["OutlookAI.Core.Com.OutlookComSession.IsComCallFailure"] = "classifies an exception",
        ["OutlookAI.Core.Com.OutlookComSession.GetStores"] = "reads the profile's stores",
        ["OutlookAI.Core.Com.OutlookComSession.GetStoreDetails"] = "reads the profile's stores and their Exchange type",
        ["OutlookAI.Core.Com.OutlookComSession.GetProfileName"] = "reads the name of the profile Outlook runs with",
        ["OutlookAI.Core.Com.OutlookComSession.CountFolders"] = "reads each folder's number of items, as the search check does (question 260)",
        ["OutlookAI.Core.Com.OutlookComSession.CountsOf"] = "turns a mailbox's table that was read into counts; asks nothing",
        ["OutlookAI.Core.Com.OutlookComSession.CountOutboxItems"] = "counts the items in each Outbox",
        ["OutlookAI.Core.Com.OutlookComSession.FindMails"] = "reads the rows of one folder's table; no mail is opened",
        ["OutlookAI.Core.Com.OutlookComSession.TryOpenItem"] = "opens an item by entry id (GetItemFromID) and reads it; never displays it",
        ["OutlookAI.Core.Com.OutlookComSession.TryGetAttachmentFileNames"] = "reads an item's attachment names",
        ["OutlookAI.Core.Com.OutlookComSession.WalkStoreMailItems"] = "walks a store's folders and reads their items",
        ["OutlookAI.Core.Com.OutlookComSession.SweepFoldersNewerThan"] =
            "reads the newest mails of each mailbox's default folders - the check of new mail behind the search tool",
        ["OutlookAI.Core.Com.OutlookComSession.IsReadWhole"] = "compares a folder's kind with the Outbox and Drafts",
        ["OutlookAI.Core.Com.OutlookComSession.ListFolderPaths"] = "walks a store's folder tree by reading it",
        ["OutlookAI.Core.Com.OutlookComSession.ListFolders"] = "walks a folder tree by reading it (no folder is created since Q84)",
        ["OutlookAI.Core.Com.OutlookComSession.ProbeTableSort"] = "reads one folder through Folder.GetTable with each sort it is asked to try",
        ["OutlookAI.Core.Com.OutlookComSession.ProbeTableDateKind"] = "reads one folder's dates through GetTable and through the items",
        ["OutlookAI.Core.Com.OutlookLiveness.Probe"] = "asks Windows whether Outlook's window answers; touches no COM",
        ["OutlookAI.Core.Com.OutlookLiveness.Describe"] = "formats a liveness reading",
        ["OutlookAI.Core.AddIn.ComObjects.Release"] = "lets go of a COM reference",
        ["OutlookAI.Core.AddIn.ComObjects.IsCallFailure"] = "classifies an exception",
        ["OutlookAI.Core.AddIn.ComObjects.DescribeFailure"] = "words an exception",
        ["OutlookAI.Core.Com.HitLocator.Locate"] = "finds the item an index row describes by reading folders and items",
        ["OutlookAI.Core.Com.HitLocator.PathsTo"] = "picks the folders of one name out of a list of folders",
        ["OutlookAI.RemediationTools.CorpusReanchor.DeriveAppliedShift"] = "computes a time shift from two dates; the re-anchor that writes is elsewhere",

        ["OutlookAI.Core.Services.MailService.CreateDefault"] = "builds the service and its gateway; attaches to nothing yet",
        ["OutlookAI.Core.Services.MailService..ctor"] = "builds the service over the gateway it is handed; attaches to nothing yet",
        ["OutlookAI.Core.Com.ComGateway..ctor"] = "builds the gateway; it attaches to Outlook only when an operation runs",
        ["OutlookAI.Core.Com.IOutlookSession.TryReadItem"] =
            "reads one item's properties - the read tool's own reader (MailService.Read); reads UnRead and never sets it",
        ["OutlookAI.Core.Com.IOutlookSession.GetStoreDetails"] = "reads the profile's stores and their Exchange type",
        ["OutlookAI.Core.Com.IOutlookSession.TryGetSendableDraftState"] =
            "reads a draft's recipients, subject and state - what the send path reads before it sends; it sends nothing",
        ["OutlookAI.Core.Com.IOutlookSession.TryDescribeFolder"] =
            "opens one folder by its entry id (GetFolderFromID) and describes it - the store the Exchange VM's stdio gate "
            + "checks a create_folder parent against; GetFolderFromID creates nothing (Q131-Q136)",
        ["OutlookAI.Core.Com.IOutlookSession.CountFolders"] = "reads each folder's number of items, as the search check does (question 260)",
        ["OutlookAI.Core.Com.IOutlookSession.CountMailboxes"] = "reads the table of each mailbox's folders, over a MAPI session of its own",
        ["OutlookAI.Core.Com.IOutlookSession.GetProfileName"] = "reads the name of the profile Outlook runs with",
        ["OutlookAI.Core.Mapi.MapiQuestions.Ask"] =
            "opens mailboxes in a MAPI session of its own and asks what the caller hands it; what that calls is judged by itself",
        ["OutlookAI.Core.Mapi.IMapiStore.OpenEntry"] = "opens a folder of a mailbox by its id; what is done with it is judged by itself",
        ["OutlookAI.Core.Mapi.IMapiFolder.GetHierarchyTable"] = "reads the table of the folders below one",
        ["OutlookAI.Core.Com.IOutlookSession.CountFoldersOnServer"] =
            "asks a mailbox's server for its folders and their numbers of items, over a MAPI session of its own; it opens no mail",
        ["OutlookAI.ComHost.Client.RemoteComGateway..ctor"] = "builds the gateway to the helper process, which starts when an operation runs",
        ["OutlookAI.ComHost.Client.RemoteComGateway.Run"] = "runs what the caller hands it in the helper; what that calls is judged by itself",
        ["OutlookAI.ComHost.Client.RemoteComGateway.get_ChildProcessId"] = "names the helper process",
        ["OutlookAI.ComHost.Client.RemoteComGateway.Dispose"] = "ends the helper process",
        ["OutlookAI.Core.Com.IOutlookSession.ListContactFolders"] = "walks the folder trees for the contacts folders and counts their items",
        ["OutlookAI.Core.Com.OutlookComSession.ListContactFolders"] = "walks the folder trees for the contacts folders and counts their items",
        ["OutlookAI.Core.Com.IOutlookSession.TryDescribeContactFolder"] = "opens one contacts folder by its entry id and describes it",
        ["OutlookAI.Core.Com.OutlookComSession.TryDescribeContactFolder"] = "opens one contacts folder by its entry id and describes it",
        ["OutlookAI.Core.Com.IOutlookSession.ReadContactRows"] = "reads one page of a contacts folder's table; no contact is opened",
        ["OutlookAI.Core.Com.OutlookComSession.ReadContactRows"] = "reads one page of a contacts folder's table; no contact is opened",
        ["OutlookAI.Core.Com.IOutlookSession.TryReadContact"] = "opens one contact by its entry id and reads its fields; it sets none",
        ["OutlookAI.Core.Com.OutlookComSession.TryReadContact"] = "opens one contact by its entry id and reads its fields; it sets none",
        ["OutlookAI.Core.Services.MailService.Dispose"] = "releases the gateway's COM session",
        ["OutlookAI.Core.Services.MailService.Search"] = "the search tool: index query plus a read-only sweep",
        ["OutlookAI.Core.Services.MailService.Read"] = "the read tool: reads one item; reads UnRead and never sets it",
        ["OutlookAI.Core.Services.MailService.Thread"] = "the thread tool: reads a conversation",
        ["OutlookAI.Core.Services.MailService.ListAccounts"] = "the list_accounts tool: reads the profile's accounts and stores",
        ["OutlookAI.Core.Services.MailService.ListFolders"] = "the list_folders tool: reads a folder tree",
        ["OutlookAI.Core.Services.MailService.FindFolder"] = "the find_folder tool: walks folder trees by reading them and returns candidates; it never acts (Q136 (ii))",
        ["OutlookAI.Core.Services.MailService.Health"] = "the outlook_health tool: reads state; its audit check opens the log for append and writes nothing",
        ["OutlookAI.Core.Services.MailService.CheckSearch"] =
            "the search check: counts items per folder in Outlook and in the index and asks Windows Search for its state (question 260)",
        ["OutlookAI.Core.Services.MailService.StoreIdOf"] = "gives a mailbox's id in the form the tools use; it asks nobody",
        ["OutlookAI.Core.Services.MailService.NewMailOf"] = "turns a sweep already made into arrival times per folder, for the search check",
        ["OutlookAI.Core.Services.MailService.FindMissingMails"] =
            "the search check's lookup: reads one folder's table and the index's rows of that folder, and pairs them (question 260)",
        ["OutlookAI.Core.Com.OutlookProcesses.InThisSession"] =
            "lists this Windows session's OUTLOOK.EXE processes (Process.GetProcessesByName and each one's session id); the "
            + "live tier's watch on Outlook holds them to read their exit codes (stream K2, question 9 (a)) and touches no mail",
    };

    /// <summary>
    /// What the in-product walk may meet and still call a read - each a reviewed case, keyed by the
    /// source member the call sits in and the late-bound member it calls, the <c>System.IO</c> call it
    /// makes (<c>File.Replace</c>), or the product member it calls (<c>SignatureManager.WriteFileSafely</c>),
    /// which the walk then does not follow from that member alone.
    /// </summary>
    internal static readonly IReadOnlyDictionary<string, string> InProductExemptions = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["OutlookAI.Core.Com.OutlookComSession.LeaveRegistry|Close"] =
            "closes the invisible pin Explorer the session itself made, when it never joined the session registry and started "
            + "Outlook, or when its window could not be read and so was never recorded (D49, Q118 (a)): a window OutlookAI owns, "
            + "never an item, a folder or the user's own window",
        ["OutlookAI.Core.Com.OutlookComSession.ClosePin|Close"] =
            "closes the lifetime pin the session itself made, as the last session out or after Outlook's Quit (Q118 (a)), and "
            + "only while its recorded window is still hidden: a window OutlookAI owns, never an item, a folder or a window a "
            + "person can see",
        ["OutlookAI.Core.Com.ComposeSurface.TryClosePinByWindow|Close"] =
            "closes the lifetime pin another OutlookAI session made, found among Outlook's Explorers by the window handle the "
            + "session registry recorded, and only while that window is hidden (Q118 (a)): a window OutlookAI owns, never an "
            + "item, a folder or a window a person can see",
        ["OutlookAI.Core.Com.OutlookSessionRegistry.TrySave|SignatureManager.WriteFileSafely"] =
            "writes OutlookAI's own session registry, %LOCALAPPDATA%\\OutlookAI\\outlook-sessions.txt (Q118 (a)), through Core's "
            + "one file replace: which OutlookAI sessions are attached to Outlook and the pin they share - never the mailbox, "
            + "the profile or the user's files. A signature write through the same member is still a finding on every other path",

        // The start record (Q176 (c), 2026-11-18): OutlookAI's own bookkeeping about Outlook's start, under
        // HKCU\Software\OutlookAI\OutlookStart - which connection is in which step, who started Outlook, when it
        // was first seen hung or with a window. Every connection and every request's gate writes it, the way
        // attaching to Outlook has always counted as a read here: no mail, no folder, no Outlook setting.
        ["OutlookAI.Core.Com.OutlookStartRecord.WriteValue|RegistryKey.CreateSubKey"] =
            "creates OutlookAI's own start-record key; no mail and no Outlook setting",
        ["OutlookAI.Core.Com.OutlookStartRecord.WriteValue|RegistryKey.SetValue"] =
            "writes one value of OutlookAI's own start record; no mail and no Outlook setting",
        ["OutlookAI.Core.Com.OutlookStartRecord.ClearNote|RegistryKey.DeleteValue"] =
            "removes the start record's not-responding note once Outlook answers again",

        // The start log (Q178 (e)): rotated past about 1 MB beside the audit log, with no mail content.
        ["OutlookAI.Core.Com.OutlookStartLog.RotateIfFull|File.Delete"] =
            "drops the previous start log when the current one is full; OutlookAI's own diagnostics file",
        ["OutlookAI.Core.Com.OutlookStartLog.RotateIfFull|File.Move"] =
            "moves a full start log aside; OutlookAI's own diagnostics file",

        // The RegisterAI status reading (Q246, 2026-12-15): OutlookAI's own record, under
        // HKCU\Software\OutlookAI\Mcp\Clients, of what RegisterAI's status verb last said about each app. An
        // outlook_health call that finds the reading older than ten minutes starts a refresh on the thread
        // pool and answers at once from what is recorded; the refresh runs RegisterAI's status verb, which
        // only reads each app's entry, and then writes this record. No mail, no Outlook setting, no app's
        // configuration.
        ["OutlookAI.Core.AddIn.RegistryMcpClientStatusStore.Write|RegistryKey.CreateSubKey"] =
            "creates OutlookAI's own key for the RegisterAI status reading, in a refresh a stale outlook_health call "
            + "starts on the thread pool; no mail and no Outlook setting",
        ["OutlookAI.Core.AddIn.RegistryMcpClientStatusStore.Write|RegistryKey.SetValue"] =
            "writes one value of OutlookAI's own RegisterAI status reading, in a refresh a stale outlook_health call "
            + "starts on the thread pool; no mail and no Outlook setting",

        // The mailboxes left out of searches (question 270, 2026-12-28): OutlookAI's own list, under
        // HKCU\Software\OutlookAI\Search\LeftOut. A search that finds one of them complete again takes its mark away, so that
        // the mailbox takes part from then on and one server says so. That does write, and it is what the person said yes to:
        // left out until it can be searched again. A mark stands only where fix_search made one, and a machine whose profile
        // refuses writes refuses fix_search too, so a search there finds none and changes nothing
        // (SearchAnswerOrRefusalTests.WhereNoMailboxIsLeftOut_NoSearchChangesTheList). Only the taking back is let through, and
        // only in these two places: leaving a mailbox out is a finding on every path.
        ["OutlookAI.Core.Services.MailService.GoThrough|ILeftOutMailboxes.TakeBack"] =
            "takes OutlookAI's own mark away that a mailbox is left out of searches, once a search finds every mail of it; the "
            + "mark is OutlookAI's, and no mail, no folder and no Outlook setting is touched",
        ["OutlookAI.Core.Services.MailService.ForgetPlacesThatOpen|ILeftOutMailboxes.TakeBack"] =
            "takes the same mark away of a mailbox that did not open and was known by its place in the profile alone, once one "
            + "that opens stands there",

        // How long the accounts keep their mail (question 260, 2026-12-28): OutlookAI's own notes, under
        // HKCU\Software\OutlookAI\Search\OfflinePeriods. A search that sees a shorter period than All notes which Outlook runs, so that
        // a later one knows whether Outlook was restarted since it became All.
        ["OutlookAI.Core.AddIn.OfflinePeriodHistory.Keep|IOfflinePeriodNotes.Write"] =
            "notes which Outlook ran while an account kept only a part of its mail, and when it was restarted after that; the notes are "
            + "OutlookAI's, and no mail, no folder and no Outlook setting is touched",

        // The index's second way in (question 265, 2026-12-28): the time limit of one question to Windows Search.
        ["OutlookAI.Core.IndexSearch.AdodbIndexClient.CreateConnection|" + PropertySet + "CommandTimeout"] =
            "sets how long the ADODB connection this member has just made waits for one question to the Windows Search index, "
            + "which only answers questions: Windows' own component and never an Outlook object",
    };

    /// <summary>
    /// What stands before the property's name in an exemption for a late-bound property SET, so that one for a call never
    /// covers a set.
    /// </summary>
    internal const string PropertySet = "set ";

    /// <summary>
    /// Test-side methods that name a write-capable MCP tool ONLY to refuse it before anything is sent -
    /// keyed by the analyzer's own description of the method (<c>Type.Member</c>), each with the reason
    /// the literal is a refusal and never a call. <c>EveryRefusalOnlyToolName_StillPointsAtRealCode</c>
    /// keeps every key on real code.
    /// </summary>
    internal static readonly IReadOnlyDictionary<string, string> RefusalOnlyToolNames = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["StdioHubOnlyGate.RefusalFor"] =
            "the Exchange VM's hub-only gate (2026-10-08) switches on the tool name to decide, before sending, whom a write "
            + "addresses and which item it touches - it returns a refusal or nothing, and sends no tool itself",
        ["StdioHubOnlyGate.TargetRefusal"] =
            "compares the tool name with 'send' to refuse a send by hit id before it is sent; it sends nothing",
        ["StdioHubOnlyGate.ReadThroughTheProduct"] =
            "compares the tool name with 'send' to read a draft's recipients the way the send path reads them; it sends nothing",
        ["McpStdioClient.DescribeAuditLogContact"] =
            "compares the tool name with 'discard_draft' to REFUSE, before sending, a call the server would answer by "
            + "writing its real audit log (Q86); the client never sends it",
    };

    /// <summary>
    /// Calls inside the test assembly the walk does not follow, keyed by the analyzer's own description of the caller and
    /// of the callee (<c>Type.Member|Type.Member</c>): each callee returns first, before it can reach any write, on a
    /// machine whose profile refuses every write - the machine a <c>Writes=Nothing</c> test is for. Each reason names the
    /// gate, and <c>ReadOnlyLiveTestTests.EveryGatedTestCall_PointsAtRealCode_AndItsGateComesFirst</c> holds it there.
    /// </summary>
    internal static readonly IReadOnlyDictionary<string, string> GatedTestCalls = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["LiveStoreCountTripwire.CollectionFinished|LiveArtifactSweep.AtCollectionEnd"] =
            "the end of every collection (stream K2, question 9 (a)): the run's items swept by tag and by the EntryIDs the "
            + "ledger recorded, and after an unexpected end of Outlook a restart and a second sweep. It returns before all of "
            + "that when LiveWriteAccess.RefusesEveryWrite(settings.MachineProfile) - where no test wrote and no Outlook is "
            + "restarted",
    };

    /// <summary>The key a product member is listed under: its type's full name, a dot, its name.</summary>
    public static string KeyOf(MethodBase method)
    {
        return TypeKeyOf(method.DeclaringType) + "." + method.Name;
    }

    /// <summary>True when <paramref name="method"/> is on the list, by its type or by its name.</summary>
    public static bool IsReadOnly(MethodBase method)
    {
        return Types.ContainsKey(TypeKeyOf(method.DeclaringType)) || Members.ContainsKey(KeyOf(method));
    }

    /// <summary>
    /// The source member a compiled method belongs to: the method itself, or - for a lambda, a local
    /// function or a state machine - the member the compiler generated it from.
    /// </summary>
    public static string SourceKeyOf(MethodBase method)
    {
        Type? type = method.DeclaringType;
        string name = method.Name;
        while (type != null && type.IsDefined(typeof(CompilerGeneratedAttribute), false) && type.DeclaringType != null)
        {
            // A state machine's type is named after its method; a display class is not, and then the
            // lambda's own name carries it.
            if (name == "MoveNext" && type.Name.StartsWith("<", StringComparison.Ordinal))
            {
                name = type.Name;
            }

            type = type.DeclaringType;
        }

        int open = name.IndexOf('<');
        int close = name.IndexOf('>');
        if (open == 0 && close > 1)
        {
            name = name.Substring(1, close - 1);
        }

        return TypeKeyOf(type) + "." + name;
    }

    /// <summary>A type's full name with generic arity and nesting normalised, so one entry covers every instantiation.</summary>
    internal static string TypeKeyOf(Type? type)
    {
        if (type == null)
        {
            return "?";
        }

        Type definition = type.IsGenericType ? type.GetGenericTypeDefinition() : type;
        string name = definition.FullName ?? definition.Name;
        int tick = name.IndexOf('`');
        return (tick >= 0 ? name.Substring(0, tick) : name).Replace('+', '.');
    }
}
