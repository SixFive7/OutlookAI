// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What outlook_health and audit_log answer.

using System;
using System.Collections.Generic;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// One mailbox in outlook_health's report on the index. There is a row for each mailbox that the index knows and
    /// for each that Outlook has, so that one the index lacks is seen.
    /// </summary>
    public sealed class StoreStaleness
    {
        /// <summary>The ID of the mailbox; null when Outlook did not list it.</summary>
        public string? StoreId { get; set; }

        public string Store { get; set; } = string.Empty;

        /// <summary>
        /// The newest mail the index has of it; null when it has none (<see cref="InLocalIndex"/>) or could not be
        /// asked.
        /// </summary>
        public DateTime? NewestIndexedUtc { get; set; }

        /// <summary>
        /// Whether the index holds anything of it. False means that a search over it is refused while it holds mail.
        /// Null when it was not looked up, or when the index may hold its mail without saying so: it is
        /// <c>ambiguous</c>, or its hash could not be read while a place of its name belongs to nobody.
        /// </summary>
        public bool? InLocalIndex { get; set; }

        /// <summary>
        /// How the mailbox was tied to its place in the index. <c>nameAndHash</c>: the place has its name and its hash,
        /// which is certain. <c>none</c>: no place has both; one with the same name alone is never taken.
        /// <c>ambiguous</c>: another mailbox of the profile has the same name and hash, so the index cannot tell their
        /// mail apart (<see cref="MatchNote"/>). <c>delegateFolder</c>: a shared mailbox, which is looked for below the
        /// account that opened it. <c>secondView</c>: another entry of a mailbox that has a row of its own. Null when
        /// the list came from the index alone, because Outlook does not run.
        /// </summary>
        public string? MatchedBy { get; set; }

        /// <summary>
        /// For <c>nameAndHash</c>, what the hash in the index was made of: <c>entryId</c> for every mailbox that is not
        /// on Exchange, and <c>profileMappingSignature</c>, <c>mappingSignature</c> or <c>entryIdAndPath</c> for one
        /// that is.
        /// </summary>
        public string? MatchedInput { get; set; }

        /// <summary>
        /// The place in the index, as <c>name($hash)</c>; for <c>ambiguous</c> the one it shares. For a data file the
        /// name there is that of its own root folder, which can differ from the name in the profile
        /// (<see cref="Store"/>).
        /// </summary>
        public string? IndexStore { get; set; }

        /// <summary>
        /// Why it was not tied, when there is something to say. For <c>ambiguous</c>, the other mailbox. For
        /// <c>none</c>, a place that has its hash under another name, as after renaming, or its name with another hash,
        /// and what of the mailbox could not be read.
        /// </summary>
        public string? MatchNote { get; set; }

        /// <summary>
        /// Other places in the index, as <c>name($hash)</c>, that carry the name of <see cref="IndexStore"/> and belong
        /// to no mailbox of this profile: what Windows Search keeps of a data file that was moved or made anew, or a
        /// mailbox of another profile. Searches leave them out. Null when there are none.
        /// </summary>
        public IReadOnlyList<string>? StoreCopies { get; set; }
    }

    /// <summary>Outlook in outlook_health.</summary>
    public sealed class OutlookHealthView
    {
        public bool Running { get; set; }

        /// <summary>
        /// True when Outlook runs without a window, as when OutlookAI started it; starting Outlook as usual opens one.
        /// Null when Outlook does not run.
        /// </summary>
        public bool? Headless { get; set; }

        /// <summary>The version of the OUTLOOK.EXE that is installed; null when it was not found.</summary>
        public string? Version { get; set; }

        /// <summary>True while the setup of OutlookAI runs, which keeps Outlook closed.</summary>
        public bool InstallerMutexHeld { get; set; }

        /// <summary>
        /// True when this server is connected and Outlook answered just now. Null when it was not asked, because it
        /// still works on an earlier call (<see cref="Busy"/>).
        /// </summary>
        public bool? ComConnected { get; set; }

        /// <summary>
        /// That Outlook is at work for an earlier call of this server, which one, and that its mailboxes were not read
        /// for that reason; null otherwise. It is no problem, so the status stays "ok".
        /// </summary>
        public string? Busy { get; set; }

        /// <summary>
        /// Whether Outlook handles its messages, as Windows says. False means that a call to it would not come back.
        /// Outlook itself is not asked, so this is right also when it hangs. Null when it does not run.
        /// </summary>
        public bool? Responding { get; set; }

        /// <summary>"not running", "starting", "responsive" or "not responding".</summary>
        public string? State { get; set; }

        /// <summary>How many mailboxes Outlook has open; null when it does not run or did not answer.</summary>
        public int? StoresReachable { get; set; }

        /// <summary>Their names.</summary>
        public IReadOnlyList<string>? Stores { get; set; }

        /// <summary>
        /// The mailboxes that did not open although Outlook answered, with what it said and, where it can be told,
        /// whose each is. They are not in <see cref="StoresReachable"/>. Null when there are none.
        /// </summary>
        public IReadOnlyList<StoreNotOpenedView>? StoresNotOpened { get; set; }

        /// <summary>
        /// The helper process that talks to Outlook: its state, its process and how often it was started again. A
        /// number that grows means that Outlook hangs again and again.
        /// </summary>
        public ComHostDiagnostics? ComHost { get; set; }

        /// <summary>
        /// The start of the Outlook that runs, and what OutlookAI had to do with it. Outlook itself is not asked, so it
        /// is there also when Outlook hangs or is starting.
        /// </summary>
        public OutlookStartHealthView? Start { get; set; }

        /// <summary>
        /// The servers of OutlookAI that use this Outlook, the hidden window that keeps it open, and whether OutlookAI
        /// had Word loaded in it. It comes from the registry. Null when Outlook does not run.
        /// </summary>
        public OutlookSessionsHealthView? Sessions { get; set; }
    }

    /// <summary>
    /// The start of Outlook in outlook_health. All of it comes from Windows, the registry and OutlookAI's own notes,
    /// and nothing from Outlook.
    /// </summary>
    public sealed class OutlookStartHealthView
    {
        /// <summary>
        /// "not-running", "settling" (it just started, and nothing is opened in it yet), "ready", or "not-responding"
        /// (it hangs, or has been starting for too long).
        /// </summary>
        public string State { get; set; } = string.Empty;

        public string? Detail { get; set; }

        /// <summary>The process, to end in Task Manager when it has to be ended.</summary>
        public int? ProcessId { get; set; }

        public DateTime? StartedUtc { get; set; }

        /// <summary>
        /// "outlookai" when OutlookAI started it; "unknown" when OutlookAI's notes do not say so, as when the user or
        /// another program did.
        /// </summary>
        public string? StartedBy { get; set; }

        /// <summary>The server of OutlookAI that started it.</summary>
        public int? StartedByServerProcessId { get; set; }

        /// <summary>Whether a window of it is on the screen now.</summary>
        public bool? HasWindow { get; set; }

        /// <summary>Whether a window of it was ever seen by OutlookAI.</summary>
        public bool? EverShowedWindow { get; set; }

        /// <summary>Since when it does not respond, as OutlookAI first saw it; null while it does.</summary>
        public DateTime? NotRespondingSinceUtc { get; set; }

        /// <summary>
        /// How far the last connection of OutlookAI to this Outlook came: "connected", "failed", or the step it is in
        /// or died in.
        /// </summary>
        public string? StartStep { get; set; }

        /// <summary>Since when it is in that step.</summary>
        public DateTime? StartStepSinceUtc { get; set; }

        /// <summary>The server that this connection is for.</summary>
        public int? StartStepServerProcessId { get; set; }

        /// <summary>Whether the add-in of OutlookAI in it is ready; null when none is set to load.</summary>
        public bool? AddInStarted { get; set; }

        /// <summary>The log of the starts, which holds nothing of any mail.</summary>
        public string LogPath { get; set; } = string.Empty;
    }

    /// <summary>
    /// Who uses this Outlook, what keeps it open and what will end it, in outlook_health. Process ids and times only.
    /// </summary>
    public sealed class OutlookSessionsHealthView
    {
        /// <summary>The servers of OutlookAI that use it, the oldest first.</summary>
        public IReadOnlyList<OutlookSessionHealthRow> Attached { get; set; } = Array.Empty<OutlookSessionHealthRow>();

        /// <summary>
        /// True when OutlookAI's notes say that OutlookAI started this Outlook; null when they do not. It is from the
        /// same note as <c>startedBy</c>.
        /// </summary>
        public bool? StartedByOutlookAI { get; set; }

        /// <summary>The hidden window that keeps Outlook open, as its handle in hex; null when there is none.</summary>
        public string? PinWindow { get; set; }

        /// <summary>The process that made this window.</summary>
        public int? PinMadeByPid { get; set; }

        /// <summary>
        /// Whether that process still uses Outlook. False means that another one took the window over, or none is left.
        /// </summary>
        public bool? PinMakerAttached { get; set; }

        public DateTime? PinSinceUtc { get; set; }

        /// <summary>
        /// When OutlookAI had Word loaded in this Outlook, for drafts that are made while it shows no window; null when
        /// it has not.
        /// </summary>
        public DateTime? PromotedUtc { get; set; }

        /// <summary>
        /// True when Outlook refused its editor for a draft, so that the next one has Word loaded again.
        /// </summary>
        public bool? NextDraftPromotes { get; set; }

        /// <summary>What keeps Outlook open and what will end it, as a sentence.</summary>
        public string WhatEndsOutlook { get; set; } = string.Empty;
    }

    /// <summary>One server of OutlookAI that uses Outlook.</summary>
    public sealed class OutlookSessionHealthRow
    {
        /// <summary>Its helper process.</summary>
        public int Pid { get; set; }

        public DateTime SinceUtc { get; set; }

        /// <summary>True when it started Outlook.</summary>
        public bool StartedOutlook { get; set; }

        /// <summary>True when it is this server.</summary>
        public bool ThisServer { get; set; }
    }

    /// <summary>The index in outlook_health.</summary>
    public sealed class IndexHealthView
    {
        /// <summary>
        /// How the index is asked ("OleDb" or "AdodbCom"), or "unavailable: ..." when it does not answer.
        /// </summary>
        public string Provider { get; set; } = string.Empty;

        public DateTime? NewestIndexedUtc { get; set; }

        /// <summary>How old that is, in minutes.</summary>
        public double? AgeMinutes { get; set; }

        /// <summary>A row for each mailbox; null when the index does not answer.</summary>
        public IReadOnlyList<StoreStaleness>? PerStore { get; set; }

        /// <summary>
        /// Places in the index, as <c>name($hash)</c>, that belong to no mailbox of this profile: those of other
        /// Outlook profiles of the user, because all share one index, and of mailboxes that were moved or removed. No
        /// search gives anything of them. Null when there was no map, as when Outlook does not run.
        /// </summary>
        public IReadOnlyList<string>? StoresNotInProfile { get; set; }

        /// <summary>How the service of Windows Search starts: automatic, manual, disabled or unknown.</summary>
        public string WSearchStartMode { get; set; } = "unknown";

        /// <summary>Whether the indexer of Windows Search runs; null when that is not known.</summary>
        public bool? IndexerProcessRunning { get; set; }
    }

    /// <summary>The audit log in outlook_health.</summary>
    public sealed class AuditHealthView
    {
        public string Path { get; set; } = string.Empty;

        /// <summary>
        /// Whether it can be written. Without it a tool that changes something reports an error after the change, and send
        /// sends nothing.
        /// </summary>
        public bool Writable { get; set; }

        public string? Error { get; set; }

        /// <summary>
        /// How often this server waited for the lock of the log until the time was up, and wrote without it. Such a
        /// line is whole and says so itself (lock="timeout"); only its order is not certain. More than 0 means that
        /// another writer held the lock for seconds.
        /// </summary>
        public long LockTimeouts { get; set; }

        /// <summary>How often this server could not open the lock at all; null for never.</summary>
        public long? LockUnavailable { get; set; }

        /// <summary>How often this server got the lock from a writer that died with it; null for never.</summary>
        public long? LockAbandoned { get; set; }
    }

    /// <summary>
    /// The Search tuning and the other tuning groups in outlook_health, from the registry values that the add-in keeps
    /// (HKCU\Software\OutlookAI\Tuning).
    /// </summary>
    public sealed class TuningHealthView
    {
        /// <summary>True when the add-in has kept them, so it is installed and has run.</summary>
        public bool Managed { get; set; }

        /// <summary>Whether tuning is on at all.</summary>
        public bool? Enabled { get; set; }

        /// <summary>Whether the group for searching is on.</summary>
        public bool? SearchEnabled { get; set; }

        /// <summary>Whether the group for keeping all mail on this PC is on.</summary>
        public bool? CachingEnabled { get; set; }

        /// <summary>Whether the group for the size of the data files is on.</summary>
        public bool? OstEnabled { get; set; }

        /// <summary>True when Outlook has to start again before a change counts.</summary>
        public bool? RestartNeeded { get; set; }

        /// <summary>
        /// The values that the add-in left alone because a policy sets them, as ids with ';' between them; null for
        /// none.
        /// </summary>
        public string? PolicyConflicts { get; set; }

        /// <summary>
        /// The values that Windows did not let the add-in write, as ids with ';' between them; null for none. The
        /// add-in writes only settings of the user, so normally there are none.
        /// </summary>
        public string? NeedsAdministrator { get; set; }

        /// <summary>When the add-in last set them.</summary>
        public string? LastReconcileUtc { get; set; }

        /// <summary>
        /// Where Outlook's own search box searches now, from the registry: "local" in the same index as the search tool
        /// (DisableServerAssistedSearch is set), or "server-assisted" on the mail server, which cuts the list short and
        /// orders it in its own way. A value set by policy goes before that of the user.
        /// </summary>
        public string? UiSearchBackend { get; set; }
    }

    /// <summary>How OutlookAI is registered in the AI apps, in outlook_health.</summary>
    public sealed class McpRegistrationHealthView
    {
        /// <summary>The program this server runs from.</summary>
        public string? RunningFrom { get; set; }

        /// <summary>
        /// What RegisterAI says that each app has, the apps that were switched off, and the last check of each. The
        /// reading is at most ten minutes old. When there is none, outlook_health has one taken in the background and does
        /// not wait for it.
        /// </summary>
        public RegisterAiHealthView? RegisterAi { get; set; }
    }

    /// <summary>What RegisterAI says that each app has, and how the last check in each went.</summary>
    public sealed class RegisterAiHealthView
    {
        /// <summary>
        /// The RegisterAI that is asked, <c>{install folder}\RegisterAI\RegisterAI.exe</c>; null when no install folder
        /// was found.
        /// </summary>
        public string? Path { get; set; }

        /// <summary>The install folder, by which an entry counts as OutlookAI's (<c>--owned-root</c>).</summary>
        public string? InstallDir { get; set; }

        /// <summary>When it was read; null when it never was.</summary>
        public string? ReadUtc { get; set; }

        /// <summary>True while it is read again in the background; a later call shows that.</summary>
        public bool? Refreshing { get; set; }

        /// <summary>
        /// Whether RegisterAI answered. False means that nothing is known of any app, which is not "nothing
        /// registered"; <see cref="Problem"/> says why.
        /// </summary>
        public bool Answered { get; set; }

        /// <summary>Why it was not asked or did not answer.</summary>
        public string? Problem { get; set; }

        /// <summary>A row for each app that RegisterAI knows, in its order; null when it did not answer.</summary>
        public IReadOnlyList<RegisterAiClientHealthView>? Clients { get; set; }

        /// <summary>
        /// The apps that were switched off in OutlookAI Settings, by RegisterAI's ids; null for none. OutlookAI
        /// registers itself in all others.
        /// </summary>
        public IReadOnlyList<string>? SwitchedOff { get; set; }

        /// <summary>
        /// Whether the apps may run OutlookAI's tools without asking, which is one switch for all: <c>approve</c> when
        /// a person turned it on, <c>unset</c> when a person turned it off, and <c>default</c> when nobody touched it.
        /// That is on: RegisterAI then approves where an app says nothing of it, and leaves what somebody wrote there.
        /// </summary>
        public string? ToolApproval { get; set; }

        /// <summary>
        /// The last check in each app, by setup, the add-in or OutlookAI Settings; null when there was none.
        /// </summary>
        public IReadOnlyList<RegisterAiPassHealthView>? LastPasses { get; set; }

        /// <summary>What kept the last check from being done at all; null when nothing did.</summary>
        public RegisterAiPassHealthView? LastProblem { get; set; }
    }

    /// <summary>The entry of OutlookAI in one app, as RegisterAI reads it.</summary>
    public sealed class RegisterAiClientHealthView
    {
        public string Client { get; set; } = "";

        public string Name { get; set; } = "";

        /// <summary>
        /// RegisterAI's word: <c>ours</c> (the entry of this install), <c>ours-stale</c> (an entry of OutlookAI that
        /// names a file that is gone, or another one), <c>foreign</c> (an entry somebody else wrote), <c>absent</c>,
        /// <c>unreadable</c>, <c>unknown</c> (the app was not found), or a word that a later RegisterAI adds.
        /// </summary>
        public string State { get; set; } = "unknown";

        /// <summary>The command in the entry, as it is written.</summary>
        public string? Command { get; set; }

        /// <summary>The file that the app finds by that command.</summary>
        public string? ResolvesTo { get; set; }

        /// <summary>The program of the app; null when it is not on this PC.</summary>
        public string? ClientPath { get; set; }

        /// <summary>
        /// Whether the app runs the tools without asking, in RegisterAI's word: <c>approve</c> when it does,
        /// <c>none</c> where the entry says nothing, or the app's own word; null where RegisterAI does not say.
        /// </summary>
        public string? ToolApproval { get; set; }

        /// <summary>What went wrong, in RegisterAI's words.</summary>
        public string? Error { get; set; }

        /// <summary>What a person has to do or know, in RegisterAI's words.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>
    /// One check of the registration, in one app or as a whole (HKCU\Software\OutlookAI\Mcp\Clients).
    /// </summary>
    public sealed class RegisterAiPassHealthView
    {
        /// <summary>RegisterAI's id of the app; null for the check as a whole.</summary>
        public string? Client { get; set; }

        /// <summary>The name of the app; null for the check as a whole.</summary>
        public string? Name { get; set; }

        /// <summary><c>install</c>, <c>update</c>, <c>launch</c>, <c>settings</c> or <c>uninstall</c>.</summary>
        public string Pass { get; set; } = "";

        /// <summary>A word of McpClientPassReport, listed in McpServer/README.md.</summary>
        public string Outcome { get; set; } = "";

        /// <summary>RegisterAI's word for what it did; null when it did not run or did not answer.</summary>
        public string? Action { get; set; }

        /// <summary>What a person reads of it, with the error and the advice of RegisterAI.</summary>
        public string Detail { get; set; } = "";

        /// <summary>The command in the entry after it; null when there is none.</summary>
        public string? Command { get; set; }

        public string? Utc { get; set; }
    }

    /// <summary>What outlook_health answers: all that this server needs, and how far the index is.</summary>
    public sealed class HealthOutcome
    {
        /// <summary>"ok" when nothing is wrong, else "degraded".</summary>
        public string Status { get; set; } = "ok";

        /// <summary>The version of OutlookAI that gives this answer.</summary>
        public string Version { get; } = typeof(HealthOutcome).Assembly.GetName().Version!.ToString();

        /// <summary>What is wrong, a line for each; null when nothing is.</summary>
        public IReadOnlyList<string>? Problems { get; set; }

        public OutlookHealthView Outlook { get; set; } = new OutlookHealthView();

        public IndexHealthView Index { get; set; } = new IndexHealthView();

        /// <summary>
        /// Whether a search can find every mail, for each mailbox. <see cref="Status"/> does not follow it, and a
        /// search makes a check of its own. Null when Outlook does not run or does not answer.
        /// </summary>
        public OutlookAI.Core.SearchCheck.SearchCheckView? SearchCheck { get; set; }

        public AuditHealthView Audit { get; set; } = new AuditHealthView();

        public TuningHealthView Tuning { get; set; } = new TuningHealthView();

        public McpRegistrationHealthView Registration { get; set; } = new McpRegistrationHealthView();

        /// <summary>What to know besides, which is no problem.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }

    /// <summary>One line of the audit log, in audit_log.</summary>
    public sealed class AuditLogEntryView
    {
        /// <summary>When it was written.</summary>
        public DateTime Utc { get; set; }

        /// <summary>What was done, such as new_draft, send_refused or move_mail.</summary>
        public string Operation { get; set; } = string.Empty;

        /// <summary>
        /// The server that wrote it. Each app session has its own, so lines with one pid are of one session. Null for a
        /// line that does not say.
        /// </summary>
        public int? Pid { get; set; }

        /// <summary>
        /// The fields of the line, by the names they are written with. The log never holds a subject or a text.
        /// </summary>
        public IReadOnlyDictionary<string, string> Fields { get; set; } = new Dictionary<string, string>();
    }

    /// <summary>What audit_log answers.</summary>
    public sealed class AuditLogOutcome
    {
        /// <summary>The log that was read, never a copy beside it.</summary>
        public string Path { get; set; } = string.Empty;

        /// <summary>The newest lines that fit the filters, the newest first.</summary>
        public IReadOnlyList<AuditLogEntryView> Entries { get; set; } = Array.Empty<AuditLogEntryView>();

        public int Returned { get; set; }

        /// <summary>How many lines fit in all.</summary>
        public int Matched { get; set; }

        /// <summary>True when older ones are left after this page (<see cref="NextToken"/>).</summary>
        public bool Truncated { get; set; }

        /// <summary>How many older ones are left; null for none.</summary>
        public long? OlderMatches { get; set; }

        /// <summary>
        /// For the next page: the resume_token, with the same filters. Null on the last page. It names a place in the
        /// log, so it is good also after this server has ended.
        /// </summary>
        public string? NextToken { get; set; }

        /// <summary>How many lines were read, also those that could not be used.</summary>
        public long LinesScanned { get; set; }

        /// <summary>Lines that are not written as this server writes them, and were left out; null for none.</summary>
        public long? MalformedLines { get; set; }

        /// <summary>Those of them whose checksum is wrong, so they are damaged; null for none.</summary>
        public long? DamagedLines { get; set; }

        /// <summary>Lines that are missing by the numbers the writers give them; null for none.</summary>
        public long? MissingLines { get; set; }

        /// <summary>Which numbers are missing, and of which writer; null for none.</summary>
        public IReadOnlyList<string>? SequenceGaps { get; set; }

        /// <summary>Lines without a checksum, which are given unchecked; null for none.</summary>
        public long? UnverifiedLines { get; set; }

        /// <summary>
        /// Lines that were written without the lock. They are whole, but their order is not certain; null for none.
        /// </summary>
        public long? LinesWithoutWriterLock { get; set; }

        /// <summary>True when the last line was still being written and was left out; null otherwise.</summary>
        public bool? IncompleteLastLine { get; set; }

        /// <summary>True when there is no log yet; null otherwise.</summary>
        public bool? LogMissing { get; set; }

        /// <summary>What to know besides; null for nothing.</summary>
        public IReadOnlyList<string>? Advice { get; set; }
    }
}
