// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.McpServer.Tests.T1;
using OutlookAI.RemediationTools;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>A contact read whole, with what it holds beside its fields.</summary>
/// <param name="FolderId">The entry id of the folder it is in.</param>
/// <param name="Contact">Its fields.</param>
/// <param name="Rest">Its subject, attachments, notes with their formatting and own property, as texts that can be compared.</param>
internal sealed record FullContact(string FolderId, TestContactReading Contact, IReadOnlyDictionary<string, object?> Rest)
{
    /// <summary>The names in <see cref="Rest"/> of the attachments, the picture among them, and of the notes as Outlook gives them with their formatting.</summary>
    internal const string Attachments = "attachments";
    internal const string NotesHash = "notes, hash";

    /// <summary>What is different in <paramref name="after"/> beside the fields.</summary>
    internal IReadOnlyList<string> DifferentBesideTheFields(FullContact after)
    {
        return Rest.Where(r => !Equals(r.Value, after.Rest[r.Key])).Select(r => r.Key + ": " + r.Value + " -> " + after.Rest[r.Key]).ToList();
    }
}

/// <summary>
/// What the contact tests fill a contact with, and how they read one whole. Every name, address and number is made up; the
/// numbers are from the ranges kept for film and television.
/// </summary>
internal sealed class LiveContactSamples
{
    private const string UserProperty = "OutlookAITest";

    private readonly string _files;

    /// <summary>Creates the samples; their pictures and files are made in <paramref name="files"/>.</summary>
    internal LiveContactSamples(string files) => _files = files;

    /// <summary>Fields with their values.</summary>
    internal static Dictionary<string, string> Values(params (string Field, string Value)[] values) => values.ToDictionary(v => v.Field, v => v.Value, StringComparer.Ordinal);

    /// <summary>A value for every field the tools may write but the two dates, because Outlook makes appointments of those.</summary>
    internal static Dictionary<string, string> Filled()
    {
        Dictionary<string, string> values = new(StringComparer.Ordinal);
        int number = 100;
        foreach (ContactField field in ContactFields.All.Where(f => f.OnContact && f.Writable && f.Kind != ContactFieldKind.Date))
        {
            values[field.Name] = field.Name switch
            {
                "FullName" => "Dr. Anna Maria Voorbeeld",
                "Title" => "Dr.",
                "FirstName" => "Anna",
                "MiddleName" => "Maria",
                "LastName" => "Voorbeeld",
                "BusinessAddress" or "HomeAddress" or "OtherAddress" => "Dorpsstraat 1\r\n1234 AB Voorbeeldstad\r\nNederland",
                _ when field.Name.EndsWith("AddressStreet", StringComparison.Ordinal) => "Dorpsstraat 1",
                _ when field.Name.EndsWith("AddressPostalCode", StringComparison.Ordinal) => "1234 AB",
                _ when field.Name.EndsWith("AddressCity", StringComparison.Ordinal) => "Voorbeeldstad",
                _ when field.Name.EndsWith("AddressCountry", StringComparison.Ordinal) => "Nederland",
                _ when field.Name.StartsWith("Email", StringComparison.Ordinal) && field.Name.EndsWith("Address", StringComparison.Ordinal) =>
                    field.Name.ToLowerInvariant() + "@example.com",
                _ when field.Name.EndsWith("Page", StringComparison.Ordinal) || field.Name is "FTPSite" or "InternetFreeBusyAddress" =>
                    "https://example.com/" + field.Name,
                _ when field.IsNumber => "020 7946 0" + (number++).ToString(CultureInfo.InvariantCulture),
                _ => field.Kind switch
                {
                    ContactFieldKind.Choice => field.Choices[^1],
                    ContactFieldKind.YesNo => "true",
                    ContactFieldKind.List => "One, Two",
                    _ => "Made up " + field.Name,
                },
            };
        }

        return values;
    }

    /// <summary>
    /// Makes a contact with every field, a picture, a file, formatted notes and a property of a person's own, and gives its entry
    /// id. <paramref name="own"/> goes over what <see cref="Filled"/> has.
    /// </summary>
    internal string MakeFull(LiveContacts contacts, string store, params (string Field, string Value)[] own)
    {
        LiveStoreWriteGuard.Assert(store, StoreWriteKind.Contact, "make a contact with every field");
        Dictionary<string, string> values = Filled();
        values[ContactFields.Photo] = Picture("full.png", 90);
        foreach ((string field, string value) in own)
        {
            values[field] = value;
        }

        return contacts.Create(
            store,
            values,
            beforeSave: i =>
            {
                FormatNotes(i);
                AttachText(i);
                using ComScope com = new();
                dynamic property = com.Keep(com.Keep(((dynamic)i).UserProperties).Add(UserProperty, 1, false));
                property.Value = "kept";
            },
            afterSave: i =>
            {
                // Outlook made its own of it at the first save.
                LiveContacts.SetProperty(i, "Email1DisplayName", values["Email1DisplayName"]);
                ((dynamic)i).Save();
            });
    }

    /// <summary>Gives an item notes with a word in bold and one in italic.</summary>
    internal static void FormatNotes(object item)
    {
        FormattedNotes.Set(item, Encoding.ASCII.GetBytes(@"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\f0 Plain and {\b bold} and {\i italic}.\par}"));
    }

    /// <summary>Reads a contact with what it holds beside its fields.</summary>
    internal FullContact ReadFull(LiveContacts contacts, string store, string entryId) => contacts.With(store, entryId, item =>
    {
        TestContactReading contact = contacts.ReadItem(item);
        using ComScope com = new();
        string folderId = (string)com.Keep(((dynamic)item).Parent).EntryID;
        dynamic? property = com.Keep(((dynamic)item).UserProperties).Find(UserProperty);
        string? own = property == null ? null : (string?)com.Keep(property).Value;
        byte[] notes = LiveContacts.GetProperty(item, "RTFBody") as byte[] ?? Array.Empty<byte>();
        string formatted = Encoding.ASCII.GetString(notes);
        return new FullContact(folderId, contact, new Dictionary<string, object?>
        {
            ["subject"] = contact.Subject,
            [FullContact.Attachments] = string.Join(", ", contact.Attachments
                .Select(a => a.FileName + " " + Hash(BytesOf(item, a)) + (a.IsPhoto == true ? " picture" : string.Empty)).Order(StringComparer.Ordinal)),
            ["own property"] = own,
            [FullContact.NotesHash] = Hash(notes),
            ["notes, bold and italic"] = Regex.IsMatch(formatted, @"\\b(?![a-z0])") && Regex.IsMatch(formatted, @"\\i(?![a-z0])"),
        });
    });

    /// <summary>The bytes of the attachment that is marked as the contact's picture; null when there is none.</summary>
    internal byte[]? PictureOf(object item)
    {
        return LiveContacts.Attachments(item).FirstOrDefault(a => a.IsPhoto == true) is TestContactAttachment picture ? BytesOf(item, picture) : null;
    }

    /// <summary>An attachment as Outlook saves it.</summary>
    private byte[] BytesOf(object item, TestContactAttachment attachment)
    {
        string path = Path.Combine(_files, "saved-" + Guid.NewGuid().ToString("N") + "-" + attachment.FileName);
        try
        {
            using ComScope com = new();
            com.Keep(com.Keep(((dynamic)item).Attachments)[attachment.Index]).SaveAsFile(path);
            return File.ReadAllBytes(path);
        }
        finally
        {
            ScratchFiles.TryDeleteFile(path);
        }
    }

    /// <summary>A small picture, another one for each shade, and the path of its file.</summary>
    internal string Picture(string name, byte shade)
    {
        string path = Path.Combine(_files, name);
        File.WriteAllBytes(path, CorpusAttachmentContent.Png(48, 48, (x, y, channel) => (byte)(shade + x + (y * channel))));
        return path;
    }

    /// <summary>Puts a text file beside what a contact holds.</summary>
    internal void AttachText(object item)
    {
        string path = Path.Combine(_files, "beside.txt");
        File.WriteAllText(path, "Made up.");
        using ComScope com = new();
        com.Keep(com.Keep(((dynamic)item).Attachments).Add(path));
    }

    private static string Hash(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes))[..12];
}
