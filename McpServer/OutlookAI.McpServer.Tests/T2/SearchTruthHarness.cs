using System.Data;
using System.Data.OleDb;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One mail as it goes over the wire, for <see cref="LiveSearchTruthMeasurementTests"/>: what a sender writes, header by
/// header, so that a sender's name, a recipient's name, an attachment and raw HTML are exactly what the test says.
/// </summary>
internal sealed record WireMail(string Label, string Subject)
{
    public string FromName { get; init; } = "Sender Person";

    public string FromAddress { get; init; } = "sender@example.com";

    public string? ToName { get; init; }

    public string? CcName { get; init; }

    public string? CcAddress { get; init; }

    public string? Text { get; init; }

    public string? Html { get; init; }

    /// <summary>What the sender's program says the mail is written in: the Content-Language header.</summary>
    public string? Language { get; init; }

    /// <summary>When the sender's program says it was sent; null for the moment it is handed in.</summary>
    public DateTime? SentUtc { get; init; }

    public IReadOnlyList<(string Name, string Content)> Attachments { get; init; } = Array.Empty<(string, string)>();

    /// <summary>The whole message, every body base64 in UTF-8, so no line-length rule can touch the HTML.</summary>
    public string ToMime(string hubAddress, DateTime utcNow)
    {
        var sb = new StringBuilder();
        sb.Append("From: ").Append(Word(FromName)).Append(" <").Append(FromAddress).Append(">\r\n");
        sb.Append("To: ").Append(ToName == null ? string.Empty : Word(ToName) + " ").Append('<').Append(hubAddress).Append(">\r\n");
        if (CcAddress != null)
        {
            sb.Append("Cc: ").Append(CcName == null ? string.Empty : Word(CcName) + " ").Append('<').Append(CcAddress).Append(">\r\n");
        }

        sb.Append("Subject: ").Append(Word(Subject)).Append("\r\n");
        sb.Append("Date: ").Append((SentUtc ?? utcNow).ToString("ddd, dd MMM yyyy HH:mm:ss", CultureInfo.InvariantCulture)).Append(" +0000\r\n");
        sb.Append("Message-ID: <").Append(Guid.NewGuid().ToString("N")).Append("@example.com>\r\n");
        sb.Append("MIME-Version: 1.0\r\n");
        if (Language != null)
        {
            sb.Append("Content-Language: ").Append(Language).Append("\r\n");
        }

        const string Boundary = "=_search_truth_boundary";
        string type = Html != null ? "text/html" : "text/plain";
        string body = Html ?? Text ?? string.Empty;
        if (Attachments.Count == 0)
        {
            AppendPart(sb, type, null, body);
            return sb.ToString();
        }

        sb.Append("Content-Type: multipart/mixed; boundary=\"").Append(Boundary).Append("\"\r\n\r\n");
        sb.Append("--").Append(Boundary).Append("\r\n");
        AppendPart(sb, type, null, body);
        foreach ((string name, string content) in Attachments)
        {
            sb.Append("--").Append(Boundary).Append("\r\n");
            AppendPart(sb, "text/plain", name, content);
        }

        sb.Append("--").Append(Boundary).Append("--\r\n");
        return sb.ToString();
    }

    private static void AppendPart(StringBuilder sb, string type, string? fileName, string content)
    {
        sb.Append("Content-Type: ").Append(type).Append("; charset=utf-8");
        if (fileName != null)
        {
            sb.Append("; name=\"").Append(fileName).Append('"');
        }

        sb.Append("\r\nContent-Transfer-Encoding: base64\r\n");
        if (fileName != null)
        {
            sb.Append("Content-Disposition: attachment; filename=\"").Append(fileName).Append("\"\r\n");
        }

        sb.Append("\r\n");
        sb.Append(Convert.ToBase64String(Encoding.UTF8.GetBytes(content), Base64FormattingOptions.InsertLineBreaks));
        sb.Append("\r\n");
    }

    private static string Word(string value) =>
        "=?utf-8?B?" + Convert.ToBase64String(Encoding.UTF8.GetBytes(value)) + "?=";
}

/// <summary>
/// Hands raw mail to the guest's own loopback sink over SMTP, from where Outlook fetches it over POP3 like any mail from
/// outside. Loopback only, to the hub only, and only with the live tier's subject tag and the run's marker on it, so the
/// tagged sweep takes back every mail this makes.
/// </summary>
internal static class SinkInjector
{
    public static void Submit(MailSinkSettings sink, string hubAddress, string marker, IReadOnlyList<WireMail> mails)
    {
        ArgumentNullException.ThrowIfNull(sink);
        ArgumentNullException.ThrowIfNull(mails);
        string? refusal = Refuse(sink.SubmitHost, hubAddress, marker, mails.Select(m => m.Subject).ToList());
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }

        LiveStoreWriteGuard.Assert(hubAddress, StoreWriteKind.Send, nameof(SinkInjector));
        LiveRecipientGuard.Assert(new[] { hubAddress }, nameof(SinkInjector));
        using var client = new TcpClient();
        client.Connect(sink.SubmitHost, sink.SubmitPort);
        using NetworkStream stream = client.GetStream();
        stream.ReadTimeout = 60_000;
        using var reader = new StreamReader(stream, Encoding.ASCII, false, 4096, leaveOpen: true);
        Expect(reader, "220");
        Say(stream, reader, "HELO localhost", "250");
        foreach (WireMail mail in mails)
        {
            Say(stream, reader, "MAIL FROM:<" + mail.FromAddress + ">", "250");
            Say(stream, reader, "RCPT TO:<" + hubAddress + ">", "250");
            Say(stream, reader, "DATA", "354");
            string data = mail.ToMime(hubAddress, DateTime.UtcNow).Replace("\r\n.", "\r\n..", StringComparison.Ordinal);
            byte[] bytes = Encoding.ASCII.GetBytes(data + "\r\n.\r\n");
            stream.Write(bytes, 0, bytes.Length);
            Expect(reader, "250");
        }

        Say(stream, reader, "QUIT", "221");
    }

    /// <summary>Why a submission is refused, or null. Pure.</summary>
    internal static string? Refuse(string host, string hubAddress, string marker, IReadOnlyList<string> subjects)
    {
        if (!IPAddress.TryParse(host, out IPAddress? address) || !IPAddress.IsLoopback(address))
        {
            return "Raw mail goes to a loopback sink only.";
        }

        if (!hubAddress.EndsWith(".invalid", StringComparison.OrdinalIgnoreCase))
        {
            return "Raw mail goes to a test guest's hub only, whose address ends in .invalid.";
        }

        if (string.IsNullOrWhiteSpace(marker) || marker.Length < 12)
        {
            return "Marker too weak for the sweep that takes the mail back (S3).";
        }

        return subjects.All(s => LiveOutlookTestMailer.CarriesSubjectTag(s) && s.Contains(marker, StringComparison.Ordinal))
            ? null
            : "Every raw mail's subject carries the test tag and this run's marker (S3).";
    }

    private static void Say(NetworkStream stream, StreamReader reader, string line, string code)
    {
        byte[] bytes = Encoding.ASCII.GetBytes(line + "\r\n");
        stream.Write(bytes, 0, bytes.Length);
        Expect(reader, code);
    }

    private static void Expect(StreamReader reader, string code)
    {
        string? line;
        do
        {
            line = reader.ReadLine() ?? throw new IOException("the sink closed the connection");
        }
        while (line.Length > 3 && line[3] == '-');

        if (!line.StartsWith(code, StringComparison.Ordinal))
        {
            throw new IOException("the sink answered '" + line + "' where " + code + " was due");
        }
    }
}

/// <summary>What Outlook's search box shows, read off its own window: the rows it lists, selected and counted.</summary>
internal sealed record BoxReading(IReadOnlyList<string> Subjects, int Rows, int SettledMs, int? TableRows, string? Error);

/// <summary>
/// Outlook asked from outside, read only: the search box driven through <c>Explorer.Search</c> - the call that types into
/// it - and its list read through <c>SelectAllItems</c>; a folder's own mail count; what each store says about itself.
/// </summary>
internal static class OutlookAsks
{
    /// <summary>Types <paramref name="query"/> into the box of the window, in the folder shown, and reads the settled list.</summary>
    public static BoxReading Box(string storeName, string query, int olSearchScope, int settleMs = 3000, int maxMs = 25_000)
    {
        return Sta(() =>
        {
            dynamic app = Application();
            dynamic? explorer = null;
            dynamic? ns = null;
            dynamic? inbox = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                inbox = Inbox(ns, storeName);
                explorer = app.ActiveExplorer();
                if (explorer == null)
                {
                    return new BoxReading(Array.Empty<string>(), 0, 0, null, "no window");
                }

                explorer.CurrentFolder = inbox;
                explorer.ClearSearch();
                Thread.Sleep(400);
                var clock = Stopwatch.StartNew();
                explorer.Search(query, olSearchScope);
                int last = -1;
                long since = 0;
                while (clock.ElapsedMilliseconds < maxMs)
                {
                    Thread.Sleep(400);
                    int rows = SelectAll(explorer);
                    if (rows != last)
                    {
                        last = rows;
                        since = clock.ElapsedMilliseconds;
                    }
                    else if (clock.ElapsedMilliseconds - since >= settleMs)
                    {
                        break;
                    }
                }

                var subjects = new List<string>();
                dynamic selection = explorer.Selection;
                try
                {
                    int count = (int)selection.Count;
                    for (int i = 1; i <= Math.Min(count, 400); i++)
                    {
                        dynamic item = selection[i];
                        try
                        {
                            subjects.Add((string?)item.Subject ?? string.Empty);
                        }
                        finally
                        {
                            ComObjects.Release((object?)item);
                        }
                    }
                }
                finally
                {
                    ComObjects.Release((object?)selection);
                }

                int? tableRows = null;
                dynamic? view = null;
                dynamic? table = null;
                try
                {
                    view = explorer.CurrentView;
                    table = view.GetTable();
                    tableRows = (int)table.GetRowCount();
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    tableRows = null;
                }
                finally
                {
                    ComObjects.Release((object?)table);
                    ComObjects.Release((object?)view);
                }

                explorer.ClearSearch();
                return new BoxReading(subjects, last, (int)since, tableRows, null);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new BoxReading(Array.Empty<string>(), 0, 0, null, ex.GetType().Name + " 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture));
            }
            finally
            {
                ComObjects.Release((object?)inbox);
                ComObjects.Release((object?)explorer);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }

    /// <summary>The name of the Inbox of this store, in the language Outlook made it in.</summary>
    public static string InboxName(string storeName) => Sta(() =>
    {
        dynamic app = Application();
        dynamic? ns = null;
        dynamic? inbox = null;
        try
        {
            ns = app.GetNamespace("MAPI");
            inbox = Inbox(ns, storeName);
            return (string)inbox.Name;
        }
        finally
        {
            ComObjects.Release((object?)inbox);
            ComObjects.Release((object?)ns);
            ComObjects.Release((object?)app);
        }
    });

    /// <summary>
    /// What the status bar of Outlook's window says, such as "All folders are up to date", read through UI Automation. A text with an address in it is
    /// left out.
    /// </summary>
    public static string StatusBar()
    {
        const string Reader = """
            Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
            $element = [System.Windows.Automation.AutomationElement]
            $scope = [System.Windows.Automation.TreeScope]
            $main = $element::RootElement.FindFirst($scope::Children, (New-Object System.Windows.Automation.PropertyCondition($element::ClassNameProperty, 'rctrl_renwnd32')))
            if ($null -eq $main) { 'no window'; exit }
            $isBar = New-Object System.Windows.Automation.PropertyCondition($element::ControlTypeProperty, [System.Windows.Automation.ControlType]::StatusBar)
            foreach ($bar in $main.FindAll($scope::Descendants, $isBar)) {
                foreach ($part in $bar.FindAll($scope::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) { $part.Current.Name }
            }
            """;
        if (HiddenWindowsPowerShell.Run(Reader, TimeSpan.FromSeconds(60)) is not (string said, string errors))
        {
            return "the status bar did not answer within 60 s";
        }

        string[] parts = said.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Where(p => !p.Contains('@')).Distinct().ToArray();
        return parts.Length > 0 ? string.Join(" | ", parts) : "the status bar gave no text" + (errors.Length > 0 ? " and an error" : string.Empty);
    }

    /// <summary>
    /// Shows the Inbox of this store in Outlook's window, and when <paramref name="update"/> also chooses Send/Receive > Update Folder there, as a
    /// refused search tells the user to (<c>MailboxObstacle.NotAllHereYet</c>). Says what Outlook answered.
    /// </summary>
    public static string ShowInbox(string storeName, bool update) => Sta(() =>
    {
        dynamic app = Application();
        dynamic? explorer = null;
        dynamic? ns = null;
        dynamic? inbox = null;
        dynamic? bars = null;
        try
        {
            ns = app.GetNamespace("MAPI");
            inbox = Inbox(ns, storeName);
            explorer = app.ActiveExplorer();
            if (explorer == null)
            {
                return "Outlook shows no window";
            }

            explorer.CurrentFolder = inbox;
            if (!update)
            {
                return "the Inbox is shown";
            }

            bars = explorer.CommandBars;
            if (!(bool)bars.GetEnabledMso("UpdateFolder"))
            {
                return "Update Folder is greyed out";
            }

            bars.ExecuteMso("UpdateFolder");
            return "Update Folder was chosen";
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return "Outlook refused, 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
        }
        finally
        {
            ComObjects.Release((object?)bars);
            ComObjects.Release((object?)inbox);
            ComObjects.Release((object?)explorer);
            ComObjects.Release((object?)ns);
            ComObjects.Release((object?)app);
        }
    });

    /// <summary>PR_CONTENT_COUNT of the store's folders, by name, the Inbox and Deleted Items first of all: Outlook's side of the count.</summary>
    public static IReadOnlyDictionary<string, int> FolderCounts(string storeName)
    {
        return Sta(() =>
        {
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            dynamic app = Application();
            dynamic? ns = null;
            dynamic? store = null;
            dynamic? root = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                store = Q149Drafts.FindStore(ns, storeName);
                root = store!.GetRootFolder();
                Walk(root, string.Empty, counts);
                return (IReadOnlyDictionary<string, int>)counts;
            }
            finally
            {
                ComObjects.Release((object?)root);
                ComObjects.Release((object?)store);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }

    /// <summary>The run's own mails in one folder: the last word of each subject, which is its label, and its id.</summary>
    public static IReadOnlyList<(string Label, string Id)> Marked(string storeName, int defaultFolder, string marker)
    {
        return Sta(() =>
        {
            var found = new List<(string, string)>();
            dynamic app = Application();
            dynamic? ns = null;
            dynamic? store = null;
            dynamic? folder = null;
            dynamic? table = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                store = Q149Drafts.FindStore(ns, storeName);
                folder = store!.GetDefaultFolder(defaultFolder);
                table = folder.GetTable();
                while (!(bool)table.EndOfTable)
                {
                    dynamic row = table.GetNextRow();
                    string subject = (string?)row["Subject"] ?? string.Empty;
                    if (LiveOutlookTestMailer.CarriesSubjectTag(subject) && subject.Contains(marker, StringComparison.Ordinal))
                    {
                        found.Add((subject[(subject.LastIndexOf(' ') + 1)..], (string)row["EntryID"]));
                    }

                    ComObjects.Release((object?)row);
                }

                return (IReadOnlyList<(string, string)>)found;
            }
            finally
            {
                ComObjects.Release((object?)table);
                ComObjects.Release((object?)folder);
                ComObjects.Release((object?)store);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }

    /// <summary>
    /// Writes one property of one of this run's own mails, to make a mail Windows cannot read or one in another language:
    /// the tag and the marker both on it, or nothing is written (S3). Returns what Outlook answered.
    /// </summary>
    public static string SpoilProperty(string storeName, string entryId, string marker, string propTag, object value)
    {
        LiveStoreWriteGuard.Assert(storeName, StoreWriteKind.Draft, nameof(SpoilProperty));
        LiveArtifactLedger.Record(storeName, entryId, marker, nameof(SpoilProperty));
        return Sta(() =>
        {
            dynamic app = Application();
            dynamic? ns = null;
            dynamic? store = null;
            dynamic? item = null;
            dynamic? accessor = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                store = Q149Drafts.FindStore(ns, storeName);
                item = ns.GetItemFromID(entryId, (string)store!.StoreID);
                string subject = (string?)item.Subject ?? string.Empty;
                if (!LiveOutlookTestMailer.CarriesSubjectTag(subject) || !subject.Contains(marker, StringComparison.Ordinal))
                {
                    throw new InvalidOperationException("Refusing to write: not this run's own tagged item (S3).");
                }

                accessor = item.PropertyAccessor;
                accessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/" + propTag, value);
                item.Save();
                return "written";
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) || ex is UnauthorizedAccessException or ArgumentException)
            {
                return "refused by Outlook, 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
            }
            finally
            {
                ComObjects.Release((object?)accessor);
                ComObjects.Release((object?)item);
                ComObjects.Release((object?)store);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }

    /// <summary>One property of one item, as text, or what Outlook answered in its place; nothing is written.</summary>
    public static string Property(string storeName, string entryId, string propTag)
    {
        return Sta(() =>
        {
            dynamic app = Application();
            dynamic? ns = null;
            dynamic? store = null;
            dynamic? item = null;
            dynamic? accessor = null;
            try
            {
                ns = app.GetNamespace("MAPI");
                store = Q149Drafts.FindStore(ns, storeName);
                item = ns.GetItemFromID(entryId, (string)store!.StoreID);
                accessor = item.PropertyAccessor;
                return Convert.ToString((object?)accessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/" + propTag), CultureInfo.InvariantCulture) ?? string.Empty;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return "none (0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + ")";
            }
            finally
            {
                ComObjects.Release((object?)accessor);
                ComObjects.Release((object?)item);
                ComObjects.Release((object?)store);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }

    /// <summary>One line a store: its type and whether Outlook says instant search is on for it.</summary>
    public static IReadOnlyList<string> Stores()
    {
        return Sta(() =>
        {
            var lines = new List<string>();
            dynamic app = Application();
            dynamic? ns = null;
            object? stores = null;
            try
            {
                lines.Add("Outlook " + (string)app.Version);
                ns = app.GetNamespace("MAPI");
                stores = ns.Stores;
                foreach (StoreSlot slot in StoreWalker.Walk(stores))
                {
                    if (!slot.Opened)
                    {
                        lines.Add("store " + slot.Position + " would not open: " + slot.OpenFailure);
                        continue;
                    }

                    dynamic store = slot.Store!;
                    lines.Add("store '" + (string)store.DisplayName + "' type " + (int)store.ExchangeStoreType
                        + " data file " + (bool)store.IsDataFileStore + " instant search " + (bool)store.IsInstantSearchEnabled);
                }

                return (IReadOnlyList<string>)lines;
            }
            finally
            {
                ComObjects.Release(stores);
                ComObjects.Release((object?)ns);
                ComObjects.Release((object?)app);
            }
        });
    }

    internal static T Sta<T>(Func<T> work)
    {
        T result = default!;
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                result = work();
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        })
        {
            IsBackground = true,
            Name = "OutlookAI.SearchTruth.Sta",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (!thread.Join(TimeSpan.FromMinutes(3)))
        {
            throw new TimeoutException("Outlook did not answer within 3 minutes.");
        }

        return failure == null ? result : throw new InvalidOperationException("Outlook call failed.", failure);
    }

    internal static dynamic Application() =>
        Activator.CreateInstance(Type.GetTypeFromProgID("Outlook.Application", throwOnError: true)!)!;

    private static dynamic Inbox(dynamic ns, string storeName)
    {
        dynamic? store = Q149Drafts.FindStore(ns, storeName);
        try
        {
            return store!.GetDefaultFolder(6);
        }
        finally
        {
            ComObjects.Release((object?)store);
        }
    }

    private static int SelectAll(dynamic explorer)
    {
        dynamic? selection = null;
        try
        {
            explorer.SelectAllItems();
            selection = explorer.Selection;
            return (int)selection.Count;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return 0;
        }
        finally
        {
            ComObjects.Release((object?)selection);
        }
    }

    private static void Walk(dynamic folder, string path, Dictionary<string, int> counts)
    {
        dynamic? folders = null;
        try
        {
            folders = folder.Folders;
            int count = (int)folders.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic child = folders[i];
                dynamic? accessor = null;
                try
                {
                    string name = path + "/" + (string)child.Name;
                    accessor = child.PropertyAccessor;
                    counts[name] = (int)accessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x36020003");
                    Walk(child, name, counts);
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    counts[path + "/?" + i.ToString(CultureInfo.InvariantCulture)] = -1;
                }
                finally
                {
                    ComObjects.Release((object?)accessor);
                    ComObjects.Release((object?)child);
                }
            }
        }
        finally
        {
            ComObjects.Release((object?)folders);
        }
    }
}

/// <summary>The Windows index asked in its own SQL, with the statement's time and its error as the reading.</summary>
internal static class IndexAsks
{
    private static readonly OleDbIndexClient Client = new();

    public static IReadOnlyList<IReadOnlyDictionary<string, object?>> Rows(string sql, int max = 5000) => Client.ExecuteRows(sql, max, 60);

    public static string Quote(string value) => value.Replace("'", "''", StringComparison.Ordinal);

    public static string Text(IReadOnlyDictionary<string, object?> row, string column) =>
        row.TryGetValue(column, out object? value) && value != null ? Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty : string.Empty;

    /// <summary>The mails of <paramref name="scope"/> - rows with a message class, so no attachment - whose condition holds.</summary>
    public static IReadOnlyList<string> Urls(string scope, string condition)
    {
        return Rows("SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + Quote(scope) + "' AND " + condition)
            .Select(r => Text(r, "System.ItemUrl")).ToList();
    }

    /// <summary>The clause every count goes by: a mail is a row with a message class, and an attachment's row has none.</summary>
    private static string MailsOf(string scope) =>
        "SELECT System.ItemFolderPathDisplay, System.ItemUrl FROM SystemIndex WHERE SCOPE='" + Quote(scope) + "' AND System.Message.MessageClass IS NOT NULL";

    /// <summary>The statement that lets the index count per folder itself.</summary>
    private static string GroupOn(string scope) =>
        "GROUP ON System.ItemFolderPathDisplay AGGREGATE COUNT() AS 'Total' OVER (" + MailsOf(scope) + ")";

    /// <summary>
    /// Per folder path, the mails the index holds in <paramref name="scope"/>: one row a mail, counted here. The index's
    /// own GROUP ON answered 0x80040E25 (DB_E_ROWSNOTRELEASED) through this client in the run of 2026-12-26;
    /// <see cref="CountWays"/> holds the ways that were tried after it.
    /// </summary>
    [SuppressMessage("Security", "CA2100:Review SQL queries for security vulnerabilities",
        Justification = "A measurement on a test guest: the statement is written here round a scope the index itself gave, its quotes doubled, and Search.CollatorDSO takes no parameters.")]
    public static IReadOnlyDictionary<string, int> MailsPerFolder(string scope)
    {
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        using var connection = new OleDbConnection(OleDbIndexClient.ConnectionString);
        connection.Open();
        using OleDbCommand command = connection.CreateCommand();
        command.CommandText = MailsOf(scope);
        command.CommandTimeout = 120;
        using OleDbDataReader reader = command.ExecuteReader();
        while (reader.Read())
        {
            string path = reader.IsDBNull(0) ? "?" : reader.GetString(0);
            counts[path] = counts.TryGetValue(path, out int n) ? n + 1 : 1;
        }

        return counts;
    }

    /// <summary>Per folder path, the mails of <paramref name="scope"/>, counted by the index itself: the one way of <see cref="CountWays"/> that works, for a large mailbox.</summary>
    public static IReadOnlyDictionary<string, int> CountedByTheIndex(string scope) => ThroughAdodb(GroupOn(scope), 2);

    /// <summary>The ways to have the index count per folder in one statement, each to be tried and timed on its own.</summary>
    public static IReadOnlyList<(string Name, Func<string, IReadOnlyDictionary<string, int>> Count)> CountWays { get; } = new (string, Func<string, IReadOnlyDictionary<string, int>>)[]
    {
        ("one row a mail, counted here", MailsPerFolder),
        ("OLE DB, the groups' own rows never read", s => ThroughOleDb(GroupOn(s), CommandBehavior.Default, false)),
        ("OLE DB, each group's rows opened and closed at once", s => ThroughOleDb(GroupOn(s), CommandBehavior.Default, true)),
        ("OLE DB, column by column", s => ThroughOleDb(GroupOn(s), CommandBehavior.SequentialAccess, false)),
        ("OLE DB, column by column, each group's rows closed at once", s => ThroughOleDb(GroupOn(s), CommandBehavior.SequentialAccess, true)),
        ("ADODB, server cursor", CountedByTheIndex),
        ("ADODB, client cursor", s => ThroughAdodb(GroupOn(s), 3)),
    };

    [SuppressMessage("Security", "CA2100:Review SQL queries for security vulnerabilities",
        Justification = "A measurement on a test guest: the statement is written here round a scope the index itself gave, its quotes doubled, and Search.CollatorDSO takes no parameters.")]
    private static IReadOnlyDictionary<string, int> ThroughOleDb(string sql, CommandBehavior behavior, bool closeGroups)
    {
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        using var connection = new OleDbConnection(OleDbIndexClient.ConnectionString);
        connection.Open();
        using OleDbCommand command = connection.CreateCommand();
        command.CommandText = sql;
        command.CommandTimeout = 120;
        using OleDbDataReader reader = command.ExecuteReader(behavior);
        while (reader.Read())
        {
            string path = "?";
            int total = -1;
            for (int i = 0; i < reader.FieldCount; i++)
            {
                if (typeof(IDataReader).IsAssignableFrom(reader.GetFieldType(i)))
                {
                    if (closeGroups)
                    {
                        reader.GetData(i).Dispose();
                    }
                }
                else if (reader.GetName(i).Equals("Total", StringComparison.OrdinalIgnoreCase))
                {
                    total = Convert.ToInt32(reader.GetValue(i), CultureInfo.InvariantCulture);
                }
                else if (reader.GetValue(i) is string text)
                {
                    path = text;
                }
            }

            counts[path] = total;
        }

        return counts;
    }

    private static IReadOnlyDictionary<string, int> ThroughAdodb(string sql, int cursorLocation)
    {
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        dynamic connection = Activator.CreateInstance(Type.GetTypeFromProgID("ADODB.Connection", throwOnError: true)!)!;
        dynamic rows = Activator.CreateInstance(Type.GetTypeFromProgID("ADODB.Recordset", throwOnError: true)!)!;
        dynamic? fields = null;
        try
        {
            connection.CommandTimeout = 120;
            connection.Open(OleDbIndexClient.ConnectionString);
            rows.CursorLocation = cursorLocation;
            rows.Open(sql, connection);
            fields = rows.Fields;
            while (!(bool)rows.EOF)
            {
                string path = "?";
                int total = -1;
                for (int i = 0; i < (int)fields.Count; i++)
                {
                    dynamic field = fields.Item(i);
                    try
                    {
                        // 136 is adChapter, the column of the group's own rows.
                        if ((int)field.Type == 136)
                        {
                            continue;
                        }

                        if (((string)field.Name).Equals("Total", StringComparison.OrdinalIgnoreCase))
                        {
                            total = Convert.ToInt32((object)field.Value, CultureInfo.InvariantCulture);
                        }
                        else if ((object)field.Value is string text)
                        {
                            path = text;
                        }
                    }
                    finally
                    {
                        ComObjects.Release((object?)field);
                    }
                }

                counts[path] = total;
                rows.MoveNext();
            }

            rows.Close();
            connection.Close();
            return counts;
        }
        finally
        {
            ComObjects.Release((object?)fields);
            ComObjects.Release((object?)rows);
            ComObjects.Release((object?)connection);
        }
    }
}
