// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One part of a mail as it was sent: where it stands in the mail, what it says it is, and its decoded bytes.</summary>
public sealed record WireMailPart(
    string ContentType,
    string? Name,
    string? Disposition,
    string? ContentId,
    byte[] Bytes,
    IReadOnlyList<WireMailPart> Parts)
{
    /// <summary>This part and everything in it, outermost first.</summary>
    public IEnumerable<WireMailPart> All()
    {
        yield return this;
        foreach (WireMailPart part in Parts)
        {
            foreach (WireMailPart inner in part.All())
            {
                yield return inner;
            }
        }
    }

    /// <summary>The part's text, its bytes read as UTF-8 - enough to find an ASCII word a test put there.</summary>
    public string Text => Encoding.UTF8.GetString(Bytes);

    /// <summary>
    /// The part in one phrase: its type, what it holds, and for a leaf its name, how it is to be shown, whether it has a
    /// content id, and its size.
    /// </summary>
    public string Describe()
    {
        if (Parts.Count > 0)
        {
            return ContentType + "(" + string.Join(", ", Parts.Select(p => p.Describe())) + ")";
        }

        List<string> facts = new();
        if (Name != null)
        {
            facts.Add("name " + Name);
        }

        if (Disposition != null)
        {
            facts.Add(Disposition);
        }

        if (ContentId != null)
        {
            facts.Add("cid");
        }

        facts.Add(Bytes.Length.ToString(CultureInfo.InvariantCulture) + " bytes");
        return ContentType + "[" + string.Join("; ", facts) + "]";
    }
}

/// <summary>
/// A mail as it stood on the wire: the raw message a mail server took from Outlook, read apart. What Outlook makes of a
/// mail on arrival hides how it was sent - it unpacks a TNEF part into properties and shows a mail that looks whole -
/// while every other mail program shows that part as an attachment called winmail.dat. So a test that asks how a draft
/// leaves reads this.
/// </summary>
public sealed record MailOnTheWire(IReadOnlyDictionary<string, string> Headers, WireMailPart Root)
{
    /// <summary>Whether the mail carries Outlook's own TNEF part - winmail.dat in every program but Outlook.</summary>
    public bool HasTnef => Root.All().Any(p =>
        p.ContentType is "application/ms-tnef" or "application/vnd.ms-tnef"
        || string.Equals(p.Name, "winmail.dat", StringComparison.OrdinalIgnoreCase));

    /// <summary>Whether the mail carries an HTML text of its own, for the programs that read no TNEF.</summary>
    public bool HasHtml => Root.All().Any(p => p.ContentType == "text/html");

    /// <summary>The pictures the mail carries as parts of its own.</summary>
    public IReadOnlyList<WireMailPart> Pictures => Root.All().Where(p => p.ContentType.StartsWith("image/", StringComparison.Ordinal)).ToList();

    /// <summary>Whether the mail's HTML text shows <paramref name="part"/> in its place, by the part's content id.</summary>
    public bool ShowsInItsText(WireMailPart part)
    {
        ArgumentNullException.ThrowIfNull(part);
        return !string.IsNullOrEmpty(part.ContentId)
            && Root.All().Any(p => p.ContentType == "text/html" && p.Text.Contains("cid:" + part.ContentId, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Whether one of the mail's own texts - plain or HTML, not what lies inside a TNEF part - holds <paramref name="word"/>.</summary>
    public bool TextHolds(string word)
    {
        return Root.All().Any(p => p.ContentType is "text/plain" or "text/html" && p.Text.Contains(word, StringComparison.Ordinal));
    }

    /// <summary>The header's value, its folded lines joined; null when the mail has no such header.</summary>
    public string? Header(string name) => Headers.TryGetValue(name, out string? value) ? value : null;

    /// <summary>Reads a raw message apart.</summary>
    public static MailOnTheWire Parse(byte[] raw)
    {
        ArgumentNullException.ThrowIfNull(raw);
        string text = Encoding.Latin1.GetString(raw);
        (Dictionary<string, string> headers, string body) = Split(text);
        return new MailOnTheWire(headers, Part(headers, body, depth: 0));
    }

    private static WireMailPart Part(Dictionary<string, string> headers, string body, int depth)
    {
        string contentType = headers.TryGetValue("content-type", out string? declared) ? declared : "text/plain";
        string type = contentType.Split(';')[0].Trim().ToLowerInvariant();
        string? disposition = headers.TryGetValue("content-disposition", out string? shown) ? shown : null;
        string? name = Parameter(contentType, "name") ?? (disposition == null ? null : Parameter(disposition, "filename"));
        string? contentId = headers.TryGetValue("content-id", out string? id) ? id.Trim('<', '>', ' ') : null;
        string? boundary = Parameter(contentType, "boundary");
        if (type.StartsWith("multipart/", StringComparison.Ordinal) && boundary != null && depth < 10)
        {
            List<WireMailPart> parts = new();
            foreach (string section in Sections(body, boundary))
            {
                (Dictionary<string, string> partHeaders, string partBody) = Split(section);
                parts.Add(Part(partHeaders, partBody, depth + 1));
            }

            return new WireMailPart(type, name, null, contentId, Array.Empty<byte>(), parts);
        }

        string encoding = headers.TryGetValue("content-transfer-encoding", out string? encoded) ? encoded.Trim().ToLowerInvariant() : "7bit";
        return new WireMailPart(type, name, disposition?.Split(';')[0].Trim().ToLowerInvariant(), contentId, Decode(body, encoding), Array.Empty<WireMailPart>());
    }

    /// <summary>The headers, by name in lower case and unfolded, and what follows the first empty line.</summary>
    private static (Dictionary<string, string> Headers, string Body) Split(string text)
    {
        Dictionary<string, string> headers = new(StringComparer.OrdinalIgnoreCase);
        Match end = Regex.Match(text, "\r?\n\r?\n", RegexOptions.CultureInvariant);
        string head = text;
        string body = string.Empty;
        if (text.StartsWith("\r\n", StringComparison.Ordinal) || text.StartsWith('\n'))
        {
            head = string.Empty;
            body = text.TrimStart('\r', '\n');
        }
        else if (end.Success)
        {
            head = text[..end.Index];
            body = text[(end.Index + end.Length)..];
        }

        string unfolded = Regex.Replace(head, "\r?\n[ \t]+", " ", RegexOptions.CultureInvariant);
        foreach (string line in unfolded.Split('\n'))
        {
            int colon = line.IndexOf(':', StringComparison.Ordinal);
            if (colon > 0)
            {
                headers.TryAdd(line[..colon].Trim(), line[(colon + 1)..].Trim());
            }
        }

        return (headers, body);
    }

    /// <summary>What stands between the boundary's lines, up to its closing one.</summary>
    private static IEnumerable<string> Sections(string body, string boundary)
    {
        MatchCollection marks = Regex.Matches(
            body, "(?:^|\r?\n)--" + Regex.Escape(boundary) + "(--)?[ \t]*(?=\r?\n|$)", RegexOptions.CultureInvariant);
        for (int i = 0; i < marks.Count && !marks[i].Groups[1].Success; i++)
        {
            int from = marks[i].Index + marks[i].Length;
            int to = i + 1 < marks.Count ? marks[i + 1].Index : body.Length;
            string section = body[from..to];
            yield return section.StartsWith("\r\n", StringComparison.Ordinal) ? section[2..] : section.TrimStart('\n');
        }
    }

    private static string? Parameter(string value, string name)
    {
        Match found = Regex.Match(value, ";\\s*" + name + "\\s*=\\s*(?:\"([^\"]*)\"|([^;\\s]+))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        return !found.Success ? null : found.Groups[1].Success ? found.Groups[1].Value : found.Groups[2].Value;
    }

    private static byte[] Decode(string body, string encoding)
    {
        if (encoding == "base64")
        {
            string packed = Regex.Replace(body, "[^A-Za-z0-9+/=]", string.Empty, RegexOptions.CultureInvariant);
            try
            {
                return Convert.FromBase64String(packed);
            }
            catch (FormatException)
            {
                return Array.Empty<byte>();
            }
        }

        if (encoding == "quoted-printable")
        {
            string joined = Regex.Replace(body, "=[ \t]*\r?\n", string.Empty, RegexOptions.CultureInvariant);
            string plain = Regex.Replace(
                joined,
                "=([0-9A-Fa-f]{2})",
                m => ((char)byte.Parse(m.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString(),
                RegexOptions.CultureInvariant);
            return Encoding.Latin1.GetBytes(plain);
        }

        return Encoding.Latin1.GetBytes(body);
    }
}
