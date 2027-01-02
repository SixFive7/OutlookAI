// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The names the add-in and the mail server share: registry keys and values under HKEY_CURRENT_USER, and the names
    /// in Claude Code's configuration files.
    /// <para>
    /// Each is spelled here and nowhere else, because a name that differs between the two sides gives no error:
    /// <c>outlook_health</c> would only describe another machine than the one the add-in set up.
    /// </para>
    /// </summary>
    public static class AddInServerContract
    {
        /// <summary>
        /// The add-in's own key, under HKEY_CURRENT_USER: every key of OutlookAI's below is under it, and its own
        /// settings are in it (the installer's InstallDir, the chosen model).
        /// </summary>
        public const string AppKeyPath = @"Software\OutlookAI";

        /// <summary>
        /// What that key is called while the uninstaller carries out its list, which may delete it (<c>Installer.iss</c>:
        /// <c>KeptSettingsKey</c>). <see cref="WindowsRegistry"/> writes no setting then.
        /// </summary>
        public const string KeptSettingsKeyPath = AppKeyPath + ".KeptByUninstall";

        // ===== HKCU\Software\OutlookAI\Tuning =====
        // Written by TuningReconciler, which OutlookTuningService runs in the add-in; read by
        // HealthReporting.ReadTuningState for the tuning block of outlook_health.

        public const string TuningKeyPath = AppKeyPath + @"\Tuning";

        /// <summary>
        /// DWORD, written once, when the add-in first sets the switches below. When it is absent the add-in has never
        /// tuned this machine, which outlook_health reports as not managed, where a switch that is off is reported as
        /// off.
        /// </summary>
        public const string TuningInitializedValueName = "Initialized";

        /// <summary>DWORD: the switch for the whole tuning feature.</summary>
        public const string TuningEnabledValueName = "Enabled";

        /// <summary>DWORD: the switch of one group of TuningReconciler's.</summary>
        public const string TuningSearchEnabledValueName = "SearchEnabled";
        public const string TuningCachingEnabledValueName = "CachingEnabled";
        public const string TuningOstEnabledValueName = "OstEnabled";

        /// <summary>DWORD: a value was written that Outlook takes up at its next start.</summary>
        public const string TuningRestartNeededValueName = "RestartNeeded";

        /// <summary>
        /// String: the ids, joined by ';', of the entries the last reconcile left alone because a policy sets their
        /// value, Microsoft 365 Cloud Policy or Group Policy.
        /// </summary>
        public const string TuningPolicyConflictsValueName = "PolicyConflicts";

        /// <summary>
        /// String: the ids, joined by ';', of the entries Windows refused to write in the last reconcile for lack of
        /// rights. Empty when there are none, which is normal: every value is the person's own setting.
        /// <c>outlook_health</c> reports it as <c>tuning.needsAdministrator</c>.
        /// </summary>
        public const string TuningNeedsAdministratorValueName = "NeedsAdministrator";

        /// <summary>
        /// String: ISO 8601 ("o") time of the last reconcile. It also stands in for
        /// <see cref="AddInStartupCompleteUtcValueName"/> with an add-in that does not write that one: a reconcile runs
        /// in every start of the add-in, so a time after this Outlook started says that its add-in has started.
        /// </summary>
        public const string TuningLastReconcileUtcValueName = "LastReconcileUtc";

        // ===== HKCU\Software\OutlookAI\AddIn =====
        // Written by ThisAddIn at the end of every start of the add-in inside Outlook. The mail server opens no mailbox
        // in an Outlook that has just started until this says that the add-in has finished starting there: Outlook can
        // deadlock when mailboxes are opened while its add-ins are still starting.

        /// <summary>The add-in's own start-up key, under HKEY_CURRENT_USER.</summary>
        public const string AddInKeyPath = AppKeyPath + @"\AddIn";

        /// <summary>DWORD: the process id of the OUTLOOK.EXE whose add-in finished starting last.</summary>
        public const string AddInStartupProcessIdValueName = "StartupProcessId";

        /// <summary>
        /// String: ISO 8601 ("o") UTC time that start finished. The pair counts for this Outlook only when the id is
        /// this Outlook's and the time is not before it started, so a reader that comes between the two writes, or
        /// after a process id was used again, sees no stamp and not a wrong one.
        /// </summary>
        public const string AddInStartupCompleteUtcValueName = "StartupCompleteUtc";

        // ===== HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI =====
        // Outlook's registration of the add-in, written by the installer (Installer.iss). With the add-in not set to
        // load there, the server does not wait for its start-up stamp.

        /// <summary>The add-in's registration with Outlook, under HKEY_CURRENT_USER.</summary>
        public const string OutlookAddInRegistrationKeyPath = @"Software\Microsoft\Office\Outlook\Addins\OutlookAI";

        /// <summary>DWORD: how Outlook loads the add-in.</summary>
        public const string OutlookAddInLoadBehaviorValueName = "LoadBehavior";

        /// <summary>The <see cref="OutlookAddInLoadBehaviorValueName"/> that loads it at every Outlook start.</summary>
        public const int OutlookAddInLoadAtStartup = 3;

        // ===== HKCU\Software\Microsoft\Office\<major>\Outlook\Search =====
        // Outlook's own key. The path depends on the Office version and is built by OfficeSettingKeys.OutlookSearch;
        // only the name of the value is a constant.

        /// <summary>
        /// DWORD under the Outlook Search key: nonzero points Outlook's own search box at the local Windows Search
        /// index, which the agent's <c>search</c> reads too; absent or 0 leaves it on Outlook's default, a search by
        /// Exchange. The add-in's tuning writes it, and <c>HealthReporting</c> reads it back as
        /// <c>tuning.uiSearchBackend</c>, by which show_search_results tells an agent that the person's search box
        /// looks somewhere else.
        /// <para>
        /// A name typed wrongly gives no error: Outlook ignores the value, or the server reads one nobody wrote.
        /// <c>Tools/Checks/check-pinned-constants.ps1</c> (#12) holds it to one place, and to the name
        /// <c>McpServer/README.md</c> gives.
        /// </para>
        /// </summary>
        public const string DisableServerAssistedSearchValueName = "DisableServerAssistedSearch";

        // ===== HKCU\Software\OutlookAI\Mcp =====
        // What OutlookAI keeps about its registration in the AI apps. Each app's settings and record are under Clients,
        // below.

        public const string McpKeyPath = AppKeyPath + @"\Mcp";

        /// <summary>
        /// String: ISO 8601 ("o") UTC time of the add-in's last start, written once its reconcile of the apps'
        /// registrations is done, failed or not. Nothing in the product reads it; the testbed's
        /// <c>Install-OutlookAIAddIn.ps1</c> tells by it that the add-in started.
        /// </summary>
        public const string McpLastReconcileUtcValueName = "LastReconcileUtc";

        /// <summary>
        /// DWORD an older OutlookAI left: 0 when the person said no to registering with Claude Code. Nothing writes it.
        /// <c>McpClientSettingsStore</c> reads the 0, so that no stands as long as Claude Code's own switch was never
        /// set, and deletes the value when Claude Code is switched on.
        /// </summary>
        public const string McpGlobalRegistrationValueName = "GlobalRegistrationEnabled";

        /// <summary>
        /// String under <see cref="AppKeyPath"/>: the install folder, <c>{app}</c>, which <c>Installer.iss</c> writes
        /// and its uninstaller removes. The add-in finds the installed mail server and RegisterAI by it.
        /// </summary>
        public const string InstallDirValueName = "InstallDir";

        // ===== HKCU\Software\OutlookAI\Mcp\Clients\<client> =====
        // One subkey per app RegisterAI has answered about, named by RegisterAI's id for it. Three kinds of value:
        //
        // The settings a person chose in OutlookAI Settings: that OutlookAI keeps itself out of that app, and, on the
        // Clients key itself, the one for every app, whether they run OutlookAI's tools without asking. Read by
        // McpClientSettingsStore wherever the registration is reconciled - setup's helper at install and update, the
        // add-in at every Outlook start, Settings when one changes - and by outlook_health.
        //
        // What a pass still owes an app that is off: RemovalOwed, below.
        //
        // The record of the last pass, written by McpClientRecord after every reconcile, and read by OutlookAI Settings
        // and by HealthReporting for outlook_health's registration.registerAi. The same values on the Clients key
        // itself say what kept a pass from doing its work in any app, with no LastOutcome when nothing did. A record
        // for a person: nothing decides anything from it.

        /// <summary>The key holding one subkey per client, named by RegisterAI's id for it.</summary>
        public const string McpClientsKeyPath = McpKeyPath + @"\Clients";

        /// <summary>
        /// DWORD on a client's subkey: 0 keeps OutlookAI out of that app. Absent is on, except for Claude Code where
        /// <see cref="McpGlobalRegistrationValueName"/> says 0. Only what is off is kept, so switching an app on
        /// deletes the value; an older OutlookAI wrote a 1 for that, which is on as well.
        /// </summary>
        public const string McpClientRegisteredValueName = "Registered";

        /// <summary>
        /// DWORD on a client's subkey: 1 while OutlookAI still has to take its entry out of an app that is off,
        /// whatever RegisterAI reads there. Set when a person switches the app off, and kept while the removal failed
        /// or left the approval behind (RegisterAI's exit codes 1 and 6), because the entry itself can be gone then. It counts
        /// only while the app is off, and can stand there still after that.
        /// </summary>
        public const string McpClientRemovalOwedValueName = "RemovalOwed";

        /// <summary>
        /// DWORD on the Clients key, one for every app: 1 lets the apps run OutlookAI's tools without asking, 0 takes
        /// that approval away again. Absent is on, and nobody used the switch: RegisterAI approves where an app's entry
        /// says nothing of it, and a line somebody wrote there stays (<c>McpClientDefaults.ToolsWithoutAsking</c>).
        /// </summary>
        public const string McpToolsWithoutAskingValueName = "ToolsWithoutAsking";

        /// <summary>String on a client's subkey: the app's name as RegisterAI gives it, for a person.</summary>
        public const string McpClientNameValueName = "Name";

        /// <summary>String: which pass wrote the record, a word of <c>McpClientPassReport</c>.</summary>
        public const string McpClientLastPassValueName = "LastPass";

        /// <summary>String: what it came to, a word of <c>McpClientPassReport</c>.</summary>
        public const string McpClientLastOutcomeValueName = "LastOutcome";

        /// <summary>String: RegisterAI's own word for what it did, or empty when it was not run or gave no answer.</summary>
        public const string McpClientLastActionValueName = "LastAction";

        /// <summary>String: the sentence a person reads about it.</summary>
        public const string McpClientLastDetailValueName = "LastDetail";

        /// <summary>String: the same as setup's log and outlook_health have it, where that says more than a person is shown; else absent.</summary>
        public const string McpClientLastLogValueName = "LastLog";

        /// <summary>String: the command the entry names afterwards, or that would have been registered.</summary>
        public const string McpClientLastCommandValueName = "LastCommand";

        /// <summary>String: ISO 8601 ("o") UTC time of the pass.</summary>
        public const string McpClientLastPassUtcValueName = "LastPassUtc";

        // The last RegisterAI status reading, on the Clients key, shared by every process of the person: outlook_health
        // shows one at most McpClientStatusCache.MaxAge old and takes a new one in the background, never inside a call.
        // Every pass writes one too, and an uninstall and a switch a person used clear it.

        /// <summary>String: ISO 8601 ("o") UTC time the reading was taken; absent when there is none.</summary>
        public const string McpClientsStatusReadUtcValueName = "StatusReadUtc";

        /// <summary>String: RegisterAI's own answer, the JSON document as it printed it, or empty when it gave none.</summary>
        public const string McpClientsStatusDocumentValueName = "StatusDocument";

        /// <summary>String: why RegisterAI gave no answer, or empty.</summary>
        public const string McpClientsStatusProblemValueName = "StatusProblem";

        /// <summary>String: the same as outlook_health has it, where that says more than a person is shown; else empty.</summary>
        public const string McpClientsStatusLogValueName = "StatusLog";


        // ===== HKCU\Software\OutlookAI\Search\LeftOut =====
        // The mailboxes a person agreed to leave out of searches. The mail server writes a mark when it leaves one out
        // and takes it away when the mailbox can be searched again; OutlookAI Settings shows the marks and takes one
        // away when a person asks. Both go through LeftOutMailboxesRegistry.
        //
        // One REG_MULTI_SZ per mailbox, named by its store id in hex, or by its place in Outlook's list and its error
        // when Outlook does not open it (UnopenedMailbox). Its lines are "field=value", in the fields below. It is a
        // value and not a key because a value is written and deleted whole: nobody reads half a mark, and of two
        // processes that delete it at the same moment Windows tells the second that it is not there. That is how one
        // server, and no other, says that a mailbox is back.

        /// <summary>The key with one value per mailbox left out, under HKEY_CURRENT_USER.</summary>
        public const string LeftOutKeyPath = AppKeyPath + @"\Search\LeftOut";

        /// <summary>Its name in Outlook when it was left out.</summary>
        public const string LeftOutNameField = "Name";

        /// <summary>Why it could not be searched, as a refused search's reason word.</summary>
        public const string LeftOutReasonField = "Reason";

        /// <summary>ISO 8601 ("o") UTC time since when.</summary>
        public const string LeftOutSinceField = "SinceUtc";

        /// <summary>The server's one argument, with which setup starts it once after an install or an update: it loads its files and ends.</summary>
        public const string WarmUpSwitch = "--warm-up";

        /// <summary>The top-level object that holds the servers in Claude Code's files.</summary>
        public const string ServersProperty = "mcpServers";

        /// <summary>
        /// OutlookAI's member under <see cref="ServersProperty"/>, and its name in every AI app. Another name would
        /// leave the old entry behind in all of them.
        /// </summary>
        public const string ServerName = "outlookai";

        /// <summary>The member of OutlookAI's entry that names the mail server's program.</summary>
        public const string CommandProperty = "command";
    }
}
