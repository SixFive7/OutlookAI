// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Net;
using System.Net.Sockets;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One mail as it goes over the wire: what a sender writes, header by header, so that an attachment and raw HTML are exactly
/// what the test says.
/// </summary>
internal sealed record WireMail(string Label, string Subject)
{
    public string FromName { get; init; } = "Sender Person";

    public string FromAddress { get; init; } = "sender@example.com";

    public string? Text { get; init; }

    public string? Html { get; init; }

    /// <summary>When the sender's program says it was sent; null for the moment it is handed in.</summary>
    public DateTime? SentUtc { get; init; }

    public IReadOnlyList<(string Name, string Content)> Attachments { get; init; } = Array.Empty<(string, string)>();

    /// <summary>Whether it is a mail server's report that the mail it holds was not delivered (RFC 3464), of which the text is the first part.</summary>
    public bool Undelivered { get; init; }

    /// <summary>The whole message, every body base64 in UTF-8, so no line-length rule can touch the HTML.</summary>
    public string ToMime(string hubAddress, DateTime utcNow)
    {
        var sb = new StringBuilder();
        sb.Append("From: ").Append(Word(FromName)).Append(" <").Append(FromAddress).Append(">\r\n");
        sb.Append("To: <").Append(hubAddress).Append(">\r\n");
        sb.Append("Subject: ").Append(Word(Subject)).Append("\r\n");
        sb.Append("Date: ").Append((SentUtc ?? utcNow).ToString("ddd, dd MMM yyyy HH:mm:ss", CultureInfo.InvariantCulture)).Append(" +0000\r\n");
        sb.Append("Message-ID: <").Append(Guid.NewGuid().ToString("N")).Append("@example.com>\r\n");
        sb.Append("MIME-Version: 1.0\r\n");
        const string Boundary = "=_search_truth_boundary";
        string type = Html != null ? "text/html" : "text/plain";
        string body = Html ?? Text ?? string.Empty;
        if (Undelivered)
        {
            sb.Append("Content-Type: multipart/report; report-type=delivery-status; boundary=\"").Append(Boundary).Append("\"\r\n\r\n--").Append(Boundary).Append("\r\n");
            AppendPart(sb, type, null, body);
            sb.Append("--").Append(Boundary).Append("\r\nContent-Type: message/delivery-status\r\n\r\nReporting-MTA: dns; mail.example.com\r\n\r\n")
                .Append("Final-Recipient: rfc822; nobody@example.com\r\nAction: failed\r\nStatus: 5.1.1\r\nDiagnostic-Code: smtp; 550 5.1.1 no such address\r\n\r\n--")
                .Append(Boundary).Append("\r\nContent-Type: message/rfc822\r\n\r\nFrom: <").Append(hubAddress).Append(">\r\nTo: <nobody@example.com>\r\nSubject: ")
                .Append(Word(Subject)).Append("\r\n\r\nThe mail that was not delivered.\r\n--").Append(Boundary).Append("--\r\n");
            return sb.ToString();
        }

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
/// Hands raw mail over SMTP to the mail sink on the test machine itself, from where Outlook fetches it over POP3 like any mail
/// from outside. Only to a sink on this machine, only to the hub, and only with the test tag and the run's marker in the
/// subject, so that the clean-up takes back every mail this makes.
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

    /// <summary>Why a submission is refused, or null.</summary>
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
            return "Marker too weak for the sweep that takes the mail back.";
        }

        return subjects.All(s => LiveOutlookTestMailer.CarriesSubjectTag(s) && s.Contains(marker, StringComparison.Ordinal))
            ? null
            : "Every raw mail's subject has to carry the test tag and this run's marker.";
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

/// <summary>
/// Outlook asked from outside: the folders' own mail counts, the run's own mails and a property of one; and the one write there
/// is, to a mail of this run (<see cref="SpoilProperty"/>).
/// </summary>
internal static class OutlookAsks
{
    /// <summary>How many mails of one folder were received before then.</summary>
    public static int ReceivedBefore(string storeName, int defaultFolder, DateTime utc)
    {
        return Sta(() =>
        {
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
                table = folder.GetTable("@SQL=\"urn:schemas:httpmail:datereceived\" < '" + DaslDateLiteral.FormatUtc(utc) + "'");
                return (int)table.GetRowCount();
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
    /// How many items Outlook has in every folder of the store (PR_CONTENT_COUNT), by path; -1 where that could not be read.
    /// </summary>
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

    /// <summary>The run's own mails in one folder: each one's label, which is the last word of its subject, and its id.</summary>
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
    /// Writes one property of one of this run's own mails, to make a mail that Windows cannot read or one in another language.
    /// Nothing is written unless its subject carries the tag and the run's marker. Returns what Outlook answered.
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
                    throw new InvalidOperationException("Refusing to write: not this run's own tagged item.");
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

/// <summary>The Windows index, asked in its own SQL.</summary>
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

    /// <summary>
    /// Per folder path, the mails of <paramref name="scope"/>, counted by the index itself: a mail is a row with a message class, and
    /// an attachment's row has none. The answer holds a column that is itself a set of rows. ADODB reads it with its usual cursor on
    /// the server's side alone, and System.Data.OleDb in no way.
    /// </summary>
    public static IReadOnlyDictionary<string, int> CountedByTheIndex(string scope)
    {
        string sql = "GROUP ON System.ItemFolderPathDisplay AGGREGATE COUNT() AS 'Total' OVER (SELECT System.ItemFolderPathDisplay, System.ItemUrl FROM SystemIndex "
            + "WHERE SCOPE='" + Quote(scope) + "' AND System.Message.MessageClass IS NOT NULL)";
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        dynamic connection = Activator.CreateInstance(Type.GetTypeFromProgID("ADODB.Connection", throwOnError: true)!)!;
        dynamic rows = Activator.CreateInstance(Type.GetTypeFromProgID("ADODB.Recordset", throwOnError: true)!)!;
        dynamic? fields = null;
        try
        {
            connection.CommandTimeout = 120;
            connection.Open(OleDbIndexClient.ConnectionString);
            rows.CursorLocation = 2;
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
