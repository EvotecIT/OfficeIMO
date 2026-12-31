# OfficeIMO.Email

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Email)](https://www.nuget.org/packages/OfficeIMO.Email)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Email?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Email)

Reads, creates, edits and converts saved mail in .NET: EML, MSG, OFT, `winmail.dat`, PST, OST, mbox, NSF, calendars and
contacts. It works on files, needs no Outlook, and never connects to a mail server.

## Install

```powershell
dotnet add package OfficeIMO.Email
```

Two optional packages add to the same `OfficeIMO.Email` namespace, so they need no other `using` line:

```powershell
dotnet add package OfficeIMO.Email.Html   # plain text, safe HTML, HTML replies
dotnet add package OfficeIMO.Email.Pdf    # PDF and pictures of a message
```

From PowerShell, use the [PSWriteOffice](https://www.powershellgallery.com/packages/PSWriteOffice) module:

```powershell
$message = Open-OfficeEmail -Path .\message.msg
$message.Subject
$message | Save-OfficeEmail -Path .\message.eml
```

Coming from MimeKit, MsgReader or XstReader? The [switching guide](https://officeimo.com/comparisons/officeimo-email-vs-mimekit/)
maps the common calls. The support matrix starts with the [known gaps](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md#known-gaps).

## Common tasks

- [Open a message](#open-a-message) or [a file of any kind](#open-a-file-of-any-kind)
- [Get the plain text](#get-the-plain-text)
- [Save attachments](#save-attachments)
- [Convert between EML and MSG](#convert-between-eml-and-msg)
- [Open, search and export a mailbox](#open-search-and-export-a-mailbox)
- [Create a message](#create-a-message)
- [List a folder of messages](#list-a-folder-of-messages)
- [Reply and forward](#reply-and-forward)
- [Read contacts and calendars](#read-contacts-and-calendars)
- [Explain a message](#explain-what-happened-to-a-message)

### Open a message

`EmailDocument.Load` reads one `.eml`, `.msg`, `.oft`, `.emlx` or `winmail.dat` file, whatever its name says:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");

Console.WriteLine($"{message.Date:g} {message.From}: {message.Subject}");
foreach (EmailRecipient recipient in message.Recipients)
    Console.WriteLine($"{recipient.Kind}: {recipient.Address}");
foreach (EmailAttachment attachment in message.Attachments)
    Console.WriteLine($"{attachment.FileName}, {attachment.Length} bytes");
```

A file that holds no message throws `OfficeInvalidFileException`.

### List a folder of messages

Set `IncludeAttachmentContent = false` when you list, index or filter messages and don't need the attached files themselves:

```csharp
using OfficeIMO.Email;

var options = new EmailLoadOptions { IncludeAttachmentContent = false };

foreach (string path in Directory.EnumerateFiles("mail", "*.eml")) {
    using EmailDocument message = EmailDocument.Load(path, options);
    Console.WriteLine($"{message.Date:g} {message.From}: {message.Subject}");
    foreach (EmailAttachment attachment in message.Attachments)
        Console.WriteLine($"  {attachment.FileName}, {attachment.ContentType}, {attachment.Length} bytes");
}
```

The name, type and size of each attachment stay available, as do the text, recipients, calendar and contact of the message.
Only `Content` is null, so load the message again without the option before you save attachments or the message.
Large attachments then take about half the memory, and less time.
[Email performance](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-performance.md#listing-messages-without-attachment-content) has the numbers.

To search, export or convert a whole folder, open it as a mailbox. Subfolders become its folders, and EML, MSG, OFT and
EMLX files can be mixed:

```csharp
using OfficeIMO.Email.Store;

using EmailStore store = EmailStore.Open("saved-messages");

foreach (EmailStoreSearchResult result in store.Search(new EmailStoreQuery { Terms = { "invoice" } }).Results)
    Console.WriteLine($"{result.Summary.SentAt:g} {result.Summary.Subject}");

store.SaveAsPst("saved-messages.pst");
```

### Open a file of any kind

`EmailDataArtifact.Open` finds out what a file or folder is and opens it with the right class. Use it when users pick the
file, or when a folder mixes messages, mailboxes, calendars and contacts:

```csharp
using OfficeIMO.Email.Data;

using EmailDataArtifact file = EmailDataArtifact.Open("unknown-file");

Console.WriteLine(file.Kind switch {
    EmailDataArtifactKind.EmailDocument => $"Message: {file.Email!.Subject}",
    EmailDataArtifactKind.Store => $"Mailbox with {file.Store!.Folders.Count} folders",
    EmailDataArtifactKind.Calendar => $"Calendar with {file.Calendar!.GetComponents("VEVENT").Count()} events",
    EmailDataArtifactKind.Contact => $"{file.Contact!.Cards.Count} contacts",
    _ => "Outlook offline address book"
});
```

### Get the plain text

`Body.Text`, `Body.Html` and `Body.Rtf` hold what the message contains, and each can be null. `ToPlainText` from
`OfficeIMO.Email.Html` returns text from whichever is there:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");

string text = message.ToPlainText();
string withoutHistory = message.ToPlainText(new EmailIndexTextOptions { ExcludeQuotes = true, ExcludeSignatures = true });
```

Links keep their text, not their address. Quotes and signatures are recognized by the marks common mail programs leave.

### Save attachments

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
EmailAttachmentExtractionResult saved = message.ExtractAttachments("attachments",
    new EmailAttachmentExtractionOptions { UseOriginalNames = true, IncludeInline = false });

foreach (EmailAttachmentExtractionEntry entry in saved.Entries)
    Console.WriteLine(entry.OutputPath ?? $"{entry.OriginalName} not saved: {entry.Diagnostics[0].Message}");
```

Names are made safe for Windows, macOS and Linux. An existing file is never overwritten: the next one becomes
`report (2).pdf`. `IncludeInline = false` leaves out the pictures inside the message text. A file that the sender marked as
an attachment is saved even when the text also shows it. The loop above names everything it leaves out. An attached message
is saved as `.eml`.

### Convert between EML and MSG

The extension decides the format:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
message.Save("message.msg");
```

`Save` throws `OfficeConversionException` and writes nothing when the new format has no place for something, such as an
Outlook follow-up flag in EML. To save anyway and see what was left out:

```csharp
using OfficeIMO;
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
EmailSaveReport report = message.Save("message.eml", new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report });

foreach (EmailDiagnostic diagnostic in report.NativeDiagnostics)
    Console.WriteLine(diagnostic.Message);
```

### Open, search and export a mailbox

`EmailStore.Open` reads PST, OST, mbox, Notes NSF, Outlook for Mac OLM, Outlook Express DBX, Zimbra TGZ, Maildir and
Apple Mail folders, and folders of EML and MSG files. The file is not changed:

```csharp
using OfficeIMO.Email.Store;

using EmailStore mailbox = EmailStore.Open("archive.pst");

foreach (EmailStoreFolderInfo folder in mailbox.Folders)
    Console.WriteLine($"{folder.Name}: {folder.ItemCount} items");

EmailStoreSearchReport found = mailbox.Search(new EmailStoreQuery { SubjectContains = "invoice" });
foreach (EmailStoreSearchResult match in found.Results)
    Console.WriteLine($"{match.Summary.ReceivedAt:d} {match.Summary.From}: {match.Summary.Subject}");
```

`mailbox.ReadItem(match.Reference).Document` is the complete message, an ordinary `EmailDocument`. A search stops at its limits:
`found.IsComplete` tells whether it saw the whole mailbox. Add `Terms` to the query to look in bodies and attachment names too.

Export every message to its own file, or turn the mailbox into a PST:

```csharp
using OfficeIMO.Email.Store;

using EmailStore mailbox = EmailStore.Open("archive.mbox");

EmailStoreExportReport export = mailbox.SaveAsMessages("exported-mail");
Console.WriteLine($"{export.ItemsWritten} exported, {export.ItemsFailed} failed");

EmailStorePstExportReport converted = mailbox.SaveAsPst("converted.pst");
Console.WriteLine($"{converted.ItemsWritten} items converted, {converted.ItemsSkipped} skipped");
```

Both write every item they can, and the report names the items that were skipped or changed. Set
`LossPolicy = OfficeLossPolicy.Fail` to get either a PST without any loss or none.

### Create a message

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Create();
message.Subject = "June report";
message.From = new EmailAddress("ada@example.com", "Ada Example");
message.AddRecipient(EmailRecipientKind.To, new EmailAddress("ben@example.com", "Ben Example"));
message.AddRecipient(EmailRecipientKind.Cc, new EmailAddress("team@example.com"));
message.Date = DateTimeOffset.Now;
message.Body.Text = "The June report is attached.";
message.Body.Html = "<p>The June report is attached.</p><img src=\"cid:logo\">";
message.AddAttachment("report.pdf");
message.AddAttachment("logo.png", new EmailAttachmentOptions { IsInline = true, ContentId = "logo" });

message.Save("june-report.eml");
```

Saving as `.msg` or `.oft` works the same way. To send the message, pass the file or `message.ToBytes()` to an SMTP library.

### Reply and forward

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
var me = new EmailAddress("ben@example.com", "Ben Example");

EmailDocument reply = message.ReplyAll(me, "Thanks, I will read it today.").Document;
reply.Save("reply.eml");

EmailDocument forward = message.Forward(me, "For your records.",
    new EmailCompositionOptions { IncludeAttachments = true }).Document;
forward.AddRecipient(EmailRecipientKind.To, new EmailAddress("archive@example.com"));
forward.Save("forward.eml");
```

A reply starts the quotation with "On 2026-12-03 09:15 +01:00, Ann Example <ann@example.com> wrote:", and a forward with the
From, Sent, To, Cc and Subject of the original. Change the words with `EmailCompositionOptions.Wording`.

These quote the plain text only. For HTML messages use `ReplyAsHtml`, `ReplyAllAsHtml` and `ForwardAsHtml` from
`OfficeIMO.Email.Html`.

### Invite people to a meeting

```csharp
using OfficeIMO.Email;

var ann = new EmailAddress("ann@example.com", "Ann Example");
var ben = new EmailAddress("ben@example.com", "Ben Example");
var start = new DateTimeOffset(2027, 1, 7, 10, 0, 0, TimeSpan.FromHours(1));

EmailDocument request = EmailDocument.CreateMeetingRequest(ann, "Planning",
    new OutlookAppointment { Start = start, End = start.AddHours(1), Location = "Room 1" }, "Agenda: budget").Document;
request.AddRecipient(EmailRecipientKind.To, ben);
request.Save("request.eml");

EmailDocument update = request.CreateMeetingUpdate().Document;
update.Appointment!.Location = "Room 2";
update.Save("update.eml");

update.CreateMeetingCancellation().Document.Save("cancellation.eml");
update.CreateMeetingResponse(ben, OutlookMeetingCommunicationKind.ResponseAccepted).Document.Save("response.eml");
```

Each message has a calendar part that Outlook, Google and other calendars can answer or apply. Saving as `.msg` works too.
`Appointment.Uid` identifies the meeting: every update and response needs it, so keep the last message you sent, or its `Uid` and
`Sequence`. See [Meeting messages](#meeting-messages) for the details.

### Read contacts and calendars

```csharp
using OfficeIMO.Email;

using VCardDocument cards = VCardDocument.Load("contacts.vcf");
foreach (EmailDocument contact in cards.ToEmails())
    Console.WriteLine($"{contact.Contact!.DisplayName}: {contact.Contact.Email1.Address}");

IcsDocument calendar = IcsDocument.Load("team.ics");
foreach (IcsOccurrence meeting in calendar.ExpandOccurrences(DateTimeOffset.Now, DateTimeOffset.Now.AddDays(7)).Occurrences)
    Console.WriteLine($"{meeting.StartInstant:g} {meeting.Component.GetFirstProperty("SUMMARY")?.Value}");
```

`ExpandOccurrences` includes every repetition of a recurring event. Contacts and appointments in a PST or MSG are
`EmailDocument` items with `Contact` or `Appointment` set. `ToVCard` and `ToCalendar` write them to
`.vcf` and `.ics`.

### Explain what happened to a message

`ExplainAsync` lists the servers a message passed, what its headers say about SPF, DKIM and DMARC, and unusual
senders, links and attachments. It works offline and doesn't say whether a message is safe:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("received.eml");
EmailExplanation explanation = await message.ExplainAsync(new EmailExplanationOptions { HtmlInspector = new EmailHtmlInspector() });

foreach (EmailDeliveryHop hop in explanation.Delivery.Hops)
    Console.WriteLine($"{hop.From} -> {hop.By}: {hop.Delay}");
foreach (EmailFinding finding in explanation.Findings)
    Console.WriteLine($"{finding.Severity}: {finding.Message}");
```

`EmailHtmlInspector` is in `OfficeIMO.Email.Html`. Without it, links and hidden text in HTML are not checked.
[Explain a message](#explain-a-message) lists all findings.

## What it reads and writes

- EML and MIME messages, including multipart bodies, encoded headers, inline resources, attachments, and embedded messages; messages that break small MIME rules are read in full and the repair is reported
- Outlook MSG and OFT files with standard and named MAPI properties, legacy code pages, recipients, embedded messages, linked attachments, and OLE/custom-storage attachments
- MS-OXRTFCP compressed and uncompressed RTF bodies, including bounded expansion and checksum validation
- Outlook messages, appointments, contacts, tasks, journals, and sticky notes with typed read/write models
- standalone iCalendar (`.ics`) and vCard (`.vcf`/`.vcard`) documents with ordered, lossless content-line mutation, validation, bounded I/O, and standards-based EML projection
- TNEF payloads such as `winmail.dat`
- mboxo, mboxrd, mboxcl and mboxcl2 mailbox archives
- PST, OST, Outlook for Mac OLM, Zimbra TGZ, EMLX, Apple Mail, Maildir, and mailbox-directory stores
- Outlook Offline Address Book discovery, v4 entry decoding, search, validation, and offline identity resolution
- one mixed-artifact discovery API for individual messages, calendars, contacts, stores, and OAB files
- reopenable attachment content, file-backed streaming reads, and per-message mbox streaming for large or store-backed workflows
- bounded synchronous and genuinely asynchronous source/destination I/O, immutable reader configuration, cancellation, and structured diagnostics
- deterministic EML, MSG, OFT, TNEF, and mbox writing with explicit conversion-loss policy
- versioned semantic fingerprints and value-free comparison reports for migration verification and deduplication

The [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md) lists the exact coverage and limits.

MSG output includes the root storage identity, complete named-property forward and reverse mappings, and the compatibility metadata required by native Outlook. A document without an explicit date receives a deterministic creation-time fallback; set `Date` or `MessageMetadata.CreatedDate` when the real timestamp matters.

The package depends on `OfficeIMO.Rtf`, which owns RTF syntax and semantic conversion. `OfficeIMO.Email` directly declares Microsoft's code-page compatibility library because its MIME, MSG, and TNEF readers use legacy character encodings themselves. MSG compound storage is shared OfficeIMO source compiled into `OfficeIMO.Email`; it is not a public general-purpose CFB package. This keeps the product graph explicit without copying RTF or CFB logic into the facade.

## Reference

The sections below go through each area in detail. The same material by topic is on
[officeimo.com](https://officeimo.com/docs/email/).

## Attachment extraction and draft composition

Extract decoded attachments into a directory controlled by the application:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
EmailAttachmentExtractionResult extraction = message.ExtractAttachments("attachments",
    new EmailAttachmentExtractionOptions { RecurseEmbeddedMessages = true });

foreach (EmailAttachmentExtractionEntry entry in extraction.Entries) {
    Console.WriteLine($"{entry.SourcePath}: {entry.OutputPath} {entry.Sha256}");
}
```

The result is a hash and provenance manifest. Each entry keeps its original filename, logical attachment
indexes, committed path, byte count, and diagnostics. By default, file names start with an index and a hash, so they are the
same on every run and an existing file makes that entry fail. `UseOriginalNames` keeps the names from the message: characters
that Windows, macOS or Linux does not allow become an underscore, and a name that is taken gets a number, as in
`report (2).pdf`. Names that differ only in case count as the same name on every system, so the folder can be copied to
Windows or macOS. Existing files are never overwritten either way. An attached message
is saved as EML with its original bytes, so its signatures stay valid. One that was edited, has a Bcc field or comes from an
Outlook file goes through the regular writer, with its conversion and signature policies. Linked attachment paths are
never opened, hidden attachments are excluded by default, and inline attachments can be excluded explicitly.
The defaults visit at most 10,000 entries, allow 64 MiB per file and 256 MiB per operation, and permit four
levels of nested attachment traversal when enabled. A rejected streaming payload may consume one sentinel
byte beyond its limit. The aggregate budget counts decoded source reads, including failed attempts, and
generated embedded EML bytes. Embedded source content is staged once through the shared writer staging
owner; it is not reopened during serialization. `ExtractAttachmentsAsync` stages and copies source streams asynchronously.
Earlier committed files remain available if a later attachment fails or the operation
is cancelled. Keep the destination directory under application control while extraction runs.

Create reply and forward artifacts without sending them:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
var composition = new EmailCompositionOptions();
composition.OwnAddresses.Add("alias@example.com");
EmailCompositionResult reply = message.ReplyAll(new EmailAddress("me@example.com", "Example User"), "Thanks for the update.", composition);
reply.Document.Save("reply.eml");
```

`Reply` prefers Reply-To over From. `ReplyAll` also selects the original To/Cc recipients, excludes the
composing address and configured aliases, and deduplicates addresses. A reply to a message you sent yourself goes to its To
recipients. When a mailing list message names in Mail-Followup-To who gets an answer to all, `ReplyAll` goes there, and
`EMAIL_COMPOSITION_FOLLOWUP_ADDRESSES_USED` says so. Bcc is never copied. Exchange
directory addresses that need resolution produce diagnostics.

The new draft receives References and In-Reply-To. `MaxReferences`, 100 by default, limits the identifiers to the first one and
the most recent ones. A reply also continues the conversation index and topic of Outlook when the original has them. Source
transport headers, signatures, other MAPI metadata, and the original Message-ID are not inherited, and a reply has no attachments.

The subject gets one prefix, "Re:" or "Fwd:". It replaces those the subject already has, also in other languages and with a
count, such as "AW:", "WG:", "Odp:", "SV:", "TR:", "回复：" or "Re[2]:". One-letter prefixes such as the Italian "R:" stay,
because a subject can also start with them. So does an abbreviation without a space after it, such as "TR:181" or "AW:Topic".

`QuoteHeader` chooses what stands above the quotation: `Line` (the default of a reply), `Details` (the default of a forward) or
`None`. `Wording` has every word that is added, in English by default whatever the culture of the computer is:

```csharp
using System.Globalization;
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
var german = new EmailCompositionOptions {
    Wording = {
        ReplyPrefix = "AW:",
        Line = "Am {date} schrieb {sender}:",
        LineWithoutDate = "{sender} schrieb:",
        UnknownSender = "ein unbekannter Absender",
        DateFormat = "d. MMMM yyyy 'um' HH:mm",
        Culture = CultureInfo.GetCultureInfo("de-DE")
    }
};
message.Reply(new EmailAddress("me@example.com"), "Vielen Dank.", german).Document.Save("reply.eml");
```

A missing date or sender is left out, and Bcc recipients are never shown. The time has the offset the sender wrote it with.
Names, addresses and subjects of the original are added as text on one line, without marks that would change the writing direction.

`Forward` starts with no recipients. Set `EmailCompositionOptions.IncludeAttachments` to take the attachments along:

- Pictures shown inside the message become ordinary attachments, because the quotation does not show them. An invitation is
  attached as `invite.ics`.
- Attachments that Outlook hides, links to files and content that was not loaded are left out, each with an
  `EMAIL_COMPOSITION_ATTACHMENT_OMITTED` diagnostic. The signature of a signed message is left out too, because it doesn't
  apply to the forward.
- The content is shared with the original, so save the forward before you dispose the original.
- An attached message that was read from EML and not changed keeps its original bytes, so its signatures stay valid. One that
  was edited, has a Bcc field or comes from an Outlook file is written again. Its DKIM and ARC signatures are then removed with
  a warning. An S/MIME or PGP message cannot be written again without breaking its signature, so `Save` refuses it.
- A mail part cannot carry some messages unchanged, for example one with LF line endings. A signed one is then attached as a
  plain `.eml` file with its original bytes, and any other is written again.
- `Save` refuses an attached message whose `Content` you changed after `Forward`, because it no longer matches its
  `EmbeddedDocument`. Set the one you don't want to `null`.
- Appointment, contact and task fields of an Outlook item are not copied. Export them with `ToCalendar` or `ToVCard`.

These builders quote the plain-text alternative, with a 256 KiB character limit and Unicode-safe truncation.
HTML-only messages return a missing-plain-body diagnostic, and a quoted body that could not be decoded returns
`EMAIL_BODY_CONTENT_NOT_DECODED`. Inspect the result before handing a draft to a
transport such as Mailozaurr.

## Mail merge

`EmailMailMerge.Execute` makes one message per record from a template: a loaded EML, MSG or OFT file, or an
`EmailDocument` composed in code. It creates messages and sends nothing.

```csharp
using System.Globalization;
using OfficeIMO.Email;

EmailDocument template = EmailDocument.Create();
template.Subject = "Order {{Number}}";
template.From = new EmailAddress("orders@example.com", "Example Shop");
template.AddRecipient(EmailRecipientKind.To, new EmailAddress("{{Email}}", "{{Name}}"));
template.Body.Text = "Hello {{Name|customer}}, the total is {{Total:N2}} EUR.";
template.Body.Html = """
    <p>Hello {{Name|customer}},</p>
    <p>{{#Express}}Your order ships today.{{/Express}}{{^Express}}Your order ships on {{Ships:d MMMM}}.{{/Express}}</p>
    <table>
      <tr><td>{{#each Lines}}{{Item}}</td><td>{{Price:N2}}{{/each Lines}}</td></tr>
    </table>
    <p>Total: {{Total:N2}} EUR</p>
    """;

EmailMailMergeRecord order = new EmailMailMergeRecord(new Dictionary<string, object?> {
    ["Number"] = 1042,
    ["Name"] = "Zoë & Sons",
    ["Email"] = "zoe@example.com",
    ["Express"] = false,
    ["Ships"] = new DateTime(2026, 3, 5),
    ["Total"] = 1234.5m,
    ["Lines"] = new[] {
        new Dictionary<string, object?> { ["Item"] = "Desk <large>", ["Price"] = 1200m },
        new Dictionary<string, object?> { ["Item"] = "Lamp", ["Price"] = 34.5m }
    }
}).AddAttachment(new byte[] { 1, 2, 3 }, "order-1042.bin");

var options = new EmailMailMergeOptions { Culture = CultureInfo.GetCultureInfo("de-DE") };
foreach (EmailMailMergeResult result in EmailMailMerge.Execute(template, new[] { order }, options)) {
    if (result.Document == null) {
        Console.WriteLine($"Record {result.RecordIndex}: {result.Error!.Message}");
        continue;
    }
    result.Document.Save($"order-{result.RecordIndex}.eml");
    foreach (string name in result.MissingValueNames) Console.WriteLine($"No value for {name}");
}
```

| Template | Result |
| --- | --- |
| `{{Name}}`, `{{Customer.City}}` | The value, or a value of a nested dictionary |
| `{{Total:N2}}`, `{{Ships:d MMMM yyyy}}` | A number or date with a .NET format string and `Culture`, which is invariant by default |
| `{{Name\|customer}}` | The text after the bar when the value is missing or empty |
| `{{#Name}}...{{/Name}}` | Kept when the value is true or not empty. `0`, `false` and `no` count as false, also as text |
| `{{^Name}}...{{/Name}}` | Kept when the value is false, as above, empty or missing |
| `{{#each Lines}}...{{/each Lines}}` | Repeated for each row; `{{this}}` is a row that is a single value |

Fields work in the subject, both bodies, sender, recipient and receipt addresses and names, attachment names, and other
headers such as `List-Unsubscribe`. A section marker alone in a paragraph, table row or text line takes that paragraph, row or line with
it, a section from one cell to another repeats the row, and markers can also be put in HTML comments. Fields that an editor
split across inline tags, or escaped in a link, still work. Braces that cannot be read as a field stay in the message and are
reported.

Values are written as data. They are encoded in HTML, and only an `EmailMailMergeHtml` value is inserted as HTML, so never
build one from data other people supply. Values in links are encoded, addresses that could run code are refused, and a
template with fields in scripts, event attributes, `srcdoc` or embedded objects is refused as a whole. Line breaks in header values become
spaces. A recipient field takes exactly one address, so a value cannot add more; pass a list of addresses to add several on
purpose, and write `{{Copy|}}` for a recipient that may be left out.

Records are read one at a time and each result is independent of the next, so a long list does not stay in memory. A
record that cannot be merged, for example because its address is invalid or its attachment file is missing, has an `Error` and
no message, and the merge continues unless `ContinueOnError` is off. A missing field stays visible unless `RemoveMissingFields`
is set, and is reported either way together with record values that the template never uses. `EnsureComplete` turns any of
these into an exception. `EmailMailMerge.InspectTemplate` lists the names in a template and its problems before you start.

Merged messages get a new date and no Message-ID, so the transport can assign one, and leave out the template's
delivery headers and signatures. When the template also has a text or HTML body, a rich-text body is dropped if any body has fields. Signed,
encrypted and rich-text-only messages, and Outlook items such as appointments, cannot be templates. When the attachments of a
loaded template are kept in temporary files, do not dispose it before the merged messages are saved.

## Create a field-selected share copy

Create an independent EML model with a reviewed plain-text body:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
EmailShareCopyResult share = message.CreateShareCopy(new EmailShareCopyOptions {
    ReplacementSubject = "Shared discussion",
    ReplacementBodyText = "Text reviewed for sharing"
});
share.Document.Save("share.eml");
```

The default copies the original plain-text body and omits the original envelope, Bcc, threading,
extra headers, attachments, HTML/RTF, raw source, MAPI/TNEF metadata and protected wrappers.
`RetainedFields` selects subject, author, To/Cc or date. `AddressReplacements` replaces selected
addresses or omits them with a null replacement; display names require `KeepDisplayNames`.
`RetainedHeaderNames` selects extra headers, while envelope (including `Resent-*`), MIME and integrity headers remain
owned by the new artifact. `Changes` records copied, replaced and omitted field paths without
original values. Diagnostics explain removed integrity evidence, unavailable plain bodies, and copied bodies or
attachments that could not be decoded.

Select ordinary attachment indexes explicitly through `AttachmentIndexes`. Selected payload bytes
are copied independently and remain unchanged; generic filenames are used unless explicitly retained
or replaced through `AttachmentNames`. Linked paths are never opened, and embedded messages require
separate field-selected copies. Defaults allow 100 selected attachments, 64 MiB per payload, 256 MiB
total, and 2 Mi characters per retained text field. The source document is unchanged.

Review retained body text, selected extra headers and opaque attachment content before sharing.
Field selection does not anonymize their contents or preserve the original signature assurance.
The optional HTML bridge supplies bounded text projection and selected concealed-content cleanup.

## Read and write a message

```csharp
using OfficeIMO;
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("message.msg");

Console.WriteLine(message.Subject);
Console.WriteLine(message.Body.Text);

var options = new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report };
EmailSaveReport result = message.Save("message.eml", options);
foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics) {
    Console.WriteLine(diagnostic.Message);
}
```

Choose `Report` after reviewing the MSG metadata or other message features that EML cannot carry.

`Save` infers EML, MSG, OFT, or TNEF from `.eml`, `.mime`, `.msg`, `.oft`, `.tnef`, or `winmail.dat`. `Load` throws `OfficeInvalidFileException` for a file it cannot read, and `Save` throws `OfficeConversionException` instead of writing a partial file. Set `Format` when the destination name has another extension:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
message.Save("artifact.bin", new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });
```

The async API has the same shape:

```csharp
using OfficeIMO;
using OfficeIMO.Email;

using var cancellation = new CancellationTokenSource(TimeSpan.FromMinutes(1));
using EmailDocument message = await EmailDocument.LoadAsync("message.msg", cancellationToken: cancellation.Token);
var options = new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report };
await message.SaveAsync("message.eml", options, cancellation.Token);
```

Path-based saves replace an existing destination by default. Set `FileConflict` to `Fail` when exporting into a shared or
user-managed directory where claiming a new filename must be atomic and an existing artifact must remain unchanged:

```csharp
using OfficeIMO;
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
message.Save("copy.msg", new EmailSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail });
```

A load keeps what it can read. A damaged part stays available as it was sent, one damaged message does not reject an mbox
mailbox, and the load report names each problem. `HasErrors` is true when a part could not be decoded. A load throws only
when the source holds no readable message, when a limit is exceeded or when it is cancelled.

The load report carries the structured diagnostics and the number of bytes read. It is delivered once per load, before a
failed read throws:

```csharp
using OfficeIMO.Email;

var options = new EmailLoadOptions {
    MaxInputBytes = 64L * 1024L * 1024L,
    MaxAttachmentBytes = 32L * 1024L * 1024L,
    OnReport = report => {
        foreach (EmailDiagnostic diagnostic in ((EmailLoadReport)report).NativeDiagnostics) {
            Console.WriteLine($"{diagnostic.Severity}: {diagnostic.Code}: {diagnostic.Message}");
        }
    }
};

using EmailDocument message = await EmailDocument.LoadAsync("message.msg", options);
```

When attachment payloads should not be retained in managed arrays, load with `EmailReadContentStorage.TemporaryFiles`.
Ordinary MIME, MSG/OFT, and TNEF attachments become reopenable temporary-file sources while headers, bodies, recipients,
and typed Outlook fields keep the same model:

```csharp
using OfficeIMO.Email;

using EmailDocument message = await EmailDocument.LoadAsync("large-message.msg",
    new EmailLoadOptions { ContentStorage = EmailReadContentStorage.TemporaryFiles });

for (int index = 0; index < message.Attachments.Count; index++) {
    using Stream content = await message.Attachments[index].OpenContentStreamAsync();
    using FileStream file = File.Create($"attachment-{index}.bin");
    await content.CopyToAsync(file);
}
```

Dispose the document after consuming its file-backed content. Its temporary files belong to the document and become
unavailable after disposal. `Save` and `SaveAsync` consume `ContentSource` attachments through the same bounded writer
pipelines instead of first materializing the complete artifact. The async path uses asynchronous source and destination
I/O rather than wrapping the synchronous writer in a task.

The same model can be written as EML, EMLX, MSG, OFT, or TNEF. Conversion is a load followed by a save:

```csharp
using OfficeIMO.Email;

EmailDocument.Load("source.eml").Save("converted.msg");
```

Known semantic loss is blocked by default. This includes changing or cross-converting a signed/encrypted artifact,
dropping Outlook recurrence or time-zone blobs into iCalendar, converting an Exchange contact whose address depends
on an opaque entry identifier, and writing journal or sticky-note semantics as EML. Analyze the conversion before
opening a destination when the host needs to present those choices:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
var target = new EmailSaveOptions { Format = EmailFileFormat.Eml };
EmailConversionReport report = message.AnalyzeConversion(target);

foreach (EmailDiagnostic diagnostic in report.NativeDiagnostics) {
    Console.WriteLine($"{diagnostic.Severity}: {diagnostic.Code}: {diagnostic.Message}");
}

if (report.CanWrite) {
    EmailSaveReport result = message.Save("converted.eml", target);
    Console.WriteLine($"Saved, loss reported: {result.HasLoss}");
}
```

Ordinary Outlook messages convert to EML under the default policy. The conversation is written as `Thread-Topic` and
`Thread-Index`, and store bookkeeping such as entry identifiers, sizes and code pages is left out. Follow-up flags,
reactions, custom properties, hidden Bcc recipients and other values EML can't hold block the conversion, and the
diagnostic names them. Outlook contacts, appointments and tasks convert when their vCard or iCalendar part holds the
data; the diagnostic lists only what that part leaves out.

On a message that was created or read from EML, the same state is reported as a warning and the message is saved. Bcc
recipients are left out of EML so that the other recipients don't see them, which `EMAIL_BCC_RECIPIENTS_OMITTED` reports
as information. Set `IncludeBccHeader` to write them.

`Save(stream)` and `ToBytes()` write EML unless `EmailSaveOptions.Format` names another format, also for a message that
was loaded from MSG. Pass `new EmailSaveOptions { Format = message.Format }` to keep the source format.

`EmailDocument.Load` refuses files that hold no message, such as `.ics`, `.vcf` and mailbox stores, and names the class
that reads them.

Use `OfficeLossPolicy.Report` only when the application has made an explicit decision to accept a documented
loss. With that policy, opaque MAPI/TNEF metadata that has no portable EML equivalent is reported as a warning and
the common message remains writable. Every artifact writer returns the same `EmailSaveReport`. `UsedPreservedSource` says whether
the preserved bytes were written instead of regenerated content, `HasLoss` whether anything was lost, and the diagnostics
name each loss with a stable code. Transport adapters can carry that result without defining
another message or artifact model.

### Edit an EML subject while preserving the original message

```csharp
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("archive.eml", new EmailLoadOptions { PreserveRawSource = true });
message.Subject = "Revised archive summary";
EmailSaveReport edit = message.Save("archive-edited.eml", new EmailSaveOptions { PreserveRawSource = true });
```

With both options enabled, an eligible subject-only edit of a CRLF EML sets `UsedPreservedSource`.
It copies every untouched header and the MIME body byte for byte, including address groups, multipart boundaries,
and embedded messages. This path requires the buffered source and unchanged message content. Ordinary conversion
rules apply when header removal is required or the source carries transport signatures or protected content.

Regeneration reports known structure loss with `EMAIL_MIME_STRUCTURE_NOT_PRESERVED` or
`EMAIL_MIME_ADDRESS_STRUCTURE_NOT_PRESERVED`. For example, a digest container, an alternative with a different
representation order, separate inline-resource scopes, or a structured address list can exceed the editable model's
capacity. Default writes block these losses. Use `AnalyzeConversion` to inspect them before choosing an explicit loss
policy.

For plain Outlook messages, `EMAIL_RECIPIENT_ROLE_NOT_REPRESENTED_IN_EML` reports Outlook-only roles such as Room
and Resource. `EMAIL_NATIVE_ADDRESS_UNRESOLVED_FOR_EML` stops the write when an address needed for an EML header
lacks a resolved SMTP mailbox. Use the resolved address or choose a native output format to retain it.

Outlook formats have no place where a DKIM, DomainKey, or ARC signature stays valid, so saving as MSG, OFT or TNEF only
reports it as information. In EML, EMLX, mbox and every mail store export, a signature that no longer matches is removed with a
warning, unless you chose `LossPolicy = OfficeLossPolicy.Fail` or a `SignatureMutationPolicy` yourself. A chosen `Fail` refuses
the message. `SignatureMutationPolicy` counts under every loss policy: `BlockSave` refuses, `RemoveInvalidatedSignatures`
removes, and `PreserveSignatureMarkup` keeps the signature with a warning. The enum is in the `OfficeIMO` namespace. No setting
verifies signatures or overrides the separate S/MIME and PGP loss policy. `ToBytes` returns no report, so read the warnings with
`OnReport` or use `Save`. Unchanged raw-source output preserves the original bytes and headers. Regenerated output omits retained
`Content-Length`, `Content-MD5`, `Content-Digest`, `Repr-Digest`, and `Digest` headers and reports their removal.
These policies also cover embedded messages and do not mutate the input model's header collection.

Use `attachment.ReadText(maxBytes, cancellationToken)` for text attachments. It honors the
MIME `charset` (with ISO-8859-1 read as Windows-1252, as browsers do), uses a Unicode BOM when present, and returns the text, effective charset, bytes consumed, and decoding
diagnostics. Charsetless text uses UTF-8 with Windows-1252 recovery; unavailable charsets and malformed byte sequences
produce warnings. The byte limit applies to decoded attachment bytes before text decoding.

## Compare message semantics

Semantic comparison hashes a canonical, versioned projection rather than serialized bytes. The migration profile
normalizes store identity and serialization details, the strict profile includes representation details, and the
deduplication profile excludes synchronization and modification state, and MIME details such as the charset, so an EML
message matches its MSG copy. Compare only fingerprints with the same `SchemaVersion`:

```csharp
using OfficeIMO.Email;

using EmailDocument source = EmailDocument.Load("message.msg");
using EmailDocument destination = EmailDocument.Load("message.eml");
EmailSemanticComparisonReport comparison = EmailSemanticComparer.Compare(source, destination);

if (!comparison.IsMatch) {
    foreach (EmailSemanticDifference difference in comparison.Differences) {
        Console.WriteLine($"{difference.Kind}: {difference.Path}");
    }
}
```

Difference reports contain canonical paths and lengths, not message values. Before persisting fingerprints for
private mail, set a random `EmailSemanticComparisonOptions.DigestKey`; the resulting HMAC-SHA-256
fingerprints cannot be correlated without that caller-owned key.

## Read an mbox archive

An mbox file is an aggregate, so it has a dedicated reader rather than pretending to be one message:

```csharp
using OfficeIMO.Email;

using EmailMailbox mailbox = EmailMailbox.Load("archive.mbox");

foreach (EmailMailboxEntry entry in mailbox.Messages) {
    Console.WriteLine($"{entry.EnvelopeSender}: {entry.Document.Subject}");
}
```

`EmailMailbox.Save` writes mboxrd by default. Set `EmailMailboxSaveOptions.MboxVariant` for mboxo, mboxcl or mboxcl2.

| Variant | Body lines that start with `From ` | End of a message |
| --- | --- | --- |
| `Mboxo`, `Mboxrd` | Escaped with `>` | The next `From ` line |
| `Mboxcl` | Escaped with `>` | `Content-Length` |
| `Mboxcl2` | Stored unchanged | `Content-Length` |

A line that starts with `From ` begins a message when it has a date, or when a header field follows it. An unescaped sentence
such as `From here on` stays in the body.

Reading detects the variant of each message. A `Content-Length` counts only when it ends exactly at the next `From ` line
or at the end of the file; otherwise the reader looks for the next separator, so a stale length in an mboxo or mboxrd file
does no harm. A line inside the declared body that starts with `From ` and contains a time such as `12:30` and a four-digit
number still starts a new message, even in ordinary prose. When you know that a file is mboxcl or mboxcl2, set
`EmailMailboxLoadOptions.MboxVariant` (or `EmailStoreReaderOptions.MboxVariant` for a store session): such lines then stay in the
message. A length that is missing, or that does not end at a `From ` line or at the end of the file, is reported as
`EMAIL_MBOX_CONTENT_LENGTH_INVALID`, and the message ends at the next separator. A wrong length that happens to end at a later
`From ` line is accepted without a warning, and the messages before that line stay inside the first one.

For a large mailbox, enumerate or write one entry at a time:

```csharp
using OfficeIMO.Email;

// Copies the messages with attachments. Each one is read, written and released before the next.
// With the raw source, a signed message is copied instead of refused.
var load = new EmailMailboxLoadOptions { LoadOptions = new EmailLoadOptions { PreserveRawSource = true } };
var save = new EmailMailboxSaveOptions { MessageOptions = new EmailSaveOptions { PreserveRawSource = true } };
IEnumerable<EmailMailboxEntry> selected = EmailMailbox.ReadMessages("archive.mbox", load)
    .Select(item => item.Entry)
    .Where(entry => entry.Document.Attachments.Count > 0);

using Stream destination = File.Create("export.mbox");
EmailMailbox.WriteMessages(selected, destination, save);
```

An mbox file has LF line endings, so the copies are not byte for byte the same as the source.

`WriteMessages` stops at a message that it may not write because of loss, leaves the file as it was and throws.

`ReadMessages` retains at most one decoded message and restores a seekable caller-owned stream when enumeration ends.
`WriteMessages` writes one complete mailbox. A stream that can seek holds only the new entries afterwards and is rewound; if
the write stops early, it keeps its old content. A stream that cannot seek keeps the entries already written.

## Outlook item projections

MSG and TNEF properties remain available through `MapiProperties` even when no convenience property exists. Common Outlook item fields are also projected onto typed models:

```csharp
using OfficeIMO.Email;

EmailDocument item = EmailDocument.Load("meeting.msg");

if (item.OutlookItemKind == OutlookItemKind.Appointment && item.Appointment is not null) {
    Console.WriteLine(item.Appointment.Start);
    Console.WriteLine(item.Appointment.End);
    Console.WriteLine(item.Appointment.Location);
}
```

Equivalent projections are available through `Contact`, `Task`, `Journal`, and `Note`.

Personal distribution lists use `OutlookItemKind.DistributionList` and `OutlookDistributionList`. Member and One-Off
EntryIDs remain synchronized, validation enforces Outlook's per-property byte limit, and malformed identities keep
their raw bytes and diagnostics. Meeting request/response/cancellation and task request/accept/reject/update items also
have typed lifecycle projections instead of requiring message-class string switches.

Decoded appointment and task recurrence uses one `OutlookRecurrence` model across MSG, TNEF, and PST. Expansion is
always bounded and stays in local-clock space until the caller supplies either a system time zone or the decoded
Outlook time-zone definition:

```csharp
using OfficeIMO.Email;

using EmailDocument item = EmailDocument.Load("weekly-meeting.msg");
OutlookRecurrence recurrence = item.Appointment!.Recurrence!;

OutlookRecurrenceExpansionResult occurrences = recurrence.Expand(
    new OutlookRecurrenceExpansionOptions {
        WindowStart = new DateTime(2026, 7, 1),
        WindowEnd = new DateTime(2026, 8, 1),
        MaxOccurrences = 500
    });

OutlookRecurrenceIcsExportResult exported = recurrence.ToIcs();
```

Modified and deleted occurrences remain explicit. ICS import/export returns a conversion report and does not silently
drop a recurrence pattern, exception, or time-zone constraint it cannot represent.

An Outlook template uses the same model and compound-file engine as MSG while retaining its template identity:

```csharp
using OfficeIMO.Email;

EmailDocument template = EmailDocument.Load("meeting.oft");
template.Subject = "Reusable meeting request";
template.Save("updated.oft");
```

## Standalone iCalendar and vCard documents

`item.ToCalendar()` exports an Outlook appointment or task as a standalone ICS stream.
`item.ToVCard()` exports an individual contact. Both return an editable document that you can save, and give their report
to `OnReport`. Unchanged imported semantic content retains its unknown properties. Regeneration uses the same loss
checks as EML conversion and blocks opaque recurrence, nonportable addresses or changed imported semantics by
default. Select `OfficeLossPolicy.Report` explicitly when reviewing a lossy projection. These exports do not
preserve the mail envelope, ordinary attachments or transport signatures.

When a message contains several projected calendar or contact MIME parts, export retains every matching part.
The imported source byte limit applies across those parts, with at most 1,000 semantic parts per item.
MIME calendar methods are carried into roots that omit `METHOD`. Unencoded vCard property charset declarations
are updated to UTF-8; quoted-printable and Base64 payload spellings keep their source charset. These normalizations
have explicit diagnostics. Decoded parsing allows bounded UTF-8 expansion without counting it as imported bytes.

```csharp
using OfficeIMO.Email;

using EmailDocument meeting = EmailDocument.Load("meeting.msg");
meeting.ToCalendar().Save("meeting.ics");

EmailDocument[] contacts = { EmailDocument.Load("ada.msg"), EmailDocument.Load("ben.msg") };
contacts.ToVCard(new EmailPortableContentOptions { MaxOutputBytes = 8 * 1024 * 1024 }).Save("contacts.vcf");
```

`VCardDocument.ToEmails` goes the other way and returns one contact item for every card:

```csharp
using OfficeIMO;
using OfficeIMO.Email;

using VCardDocument file = VCardDocument.Load("contacts.vcf");
var options = new EmailItemImportOptions { OnReport = report => {
    foreach (OfficeDiagnostic diagnostic in report.Diagnostics) Console.WriteLine($"{diagnostic.Location}: {diagnostic.Message}");
} };
foreach (EmailDocument contact in file.ToEmails(options)) {
    Console.WriteLine($"{contact.Contact!.DisplayName}: {contact.Contact.Email1.Address}");
}
```

Each contact keeps its source card, so EML and vCard output repeat it in full. The report names card properties
that a contact has no field for, such as `X-SOCIALPROFILE`, and saving such a contact in an Outlook format needs
`OfficeLossPolicy.Report`. Labels and identifiers of the program that wrote the card, such as `X-ABLabel` and `UID`, are
listed as information and don't block a save. An anniversary, a spouse, a manager, an assistant or a child that Apple
Contacts marks with a label goes to its own contact field. A `PHOTO` that is only a web address, as in many Google
exports, is never downloaded. The contact saves without a picture, and the report has a warning. A new PST reports the
same, and its default `OfficeLossPolicy.Fail` stops at warnings.

An embedded contact photo is an attachment with `IsContactPhoto` set on the message and `PHOTO` in the vCard. The year
1604 in `Birthday` or `WeddingAnniversary` means that the year isn't known, as in Apple's cards. It is read from `--MMDD`
and written with `X-APPLE-OMIT-YEAR`.

`ToCalendar` on several items keeps separate VCALENDAR roots rather than combining timezone,
UID or METHOD scopes. Collection output has one aggregate byte limit and an item limit. The source byte limit
applies to each item's imported semantic content. Generated output is bounded while the codec accumulates it;
these options do not limit the size of a caller-created in-memory Outlook model.

`EmailContactConsolidation.Review` takes provenance-tagged `EmailContactSource` contacts. It groups candidates
by SMTP comparison key and, when supplied, a complete `OfflineAddressBookIdentityIndex` with an unambiguous
authoritative address match. Display names never create a match. Shared addresses can belong to different people,
so a candidate group is a review suggestion. `EmailContactSource.FromAddressBook` uses the OAB owner's contact
mapping and rejects distribution lists.

`EmailAddress.TryGetSmtpComparisonKey(out var key)` checks the extracted mailbox
through the Core email scheme ([RFC 5321](https://www.rfc-editor.org/rfc/rfc5321),
[RFC 5322](https://www.rfc-editor.org/rfc/rfc5322) and
[SMTPUTF8](https://www.rfc-editor.org/rfc/rfc6531)). Compare keys ordinally.
`Ada@bücher.example` and `Ada@xn--bcher-kva.example` share a key.
`ada@bücher.example` has a different local part and stays separate unless an
authoritative directory links the contacts. The original addresses remain
available for review. Resolve non-SMTP address types before comparing them.

Review groups retain conflicting field variants, ordered repeated values, parameters and source IDs.
`Consolidate(review, groupIndex, choices)` creates an independent vCard. Every conflicting field needs an explicit
zero-based choice index keyed by `EmailContactReviewField.Key`; `-1` explicitly omits that field. Required vCard
fields, output size and property limits are checked. Reviewing contacts can project opaque Outlook identity data
with warnings; inspect `review.Diagnostics` before consolidation. The APIs do not update a store or directory.

`IcsDocument` and `VCardDocument` expose the same ordered content-line model used by MIME projections. Repeated,
grouped, unknown, IANA, and `X-` properties and their parameters remain available for inspection and mutation instead
of being discarded by a narrow typed projection:

```csharp
using OfficeIMO.Email;

IcsDocument calendar = IcsDocument.Load("meeting.ics");
ContentLineComponent meeting = calendar.GetComponents("VEVENT").Single();
meeting.SetProperty("SUMMARY", "Updated planning meeting");
meeting.SetTemporalValue("DTSTART",
    IcsTemporalValue.Zoned(new DateTime(2026, 7, 20, 9, 0, 0), "Europe/Warsaw"));

IReadOnlyList<EmailDiagnostic> calendarIssues = calendar.Validate();
calendar.Save("updated.ics");

VCardDocument contacts = VCardDocument.Load("contacts.vcf");
ContentLineComponent contact = contacts.Cards[0];
contact.SetVCardText("FN", "Ada Lovelace");
contact.AddProperty("EMAIL", "ada@example.com").SetParameter("TYPE", "work");

IReadOnlyList<EmailDiagnostic> contactIssues = contacts.Validate();
contacts.Save("updated.vcf");
```

Lines that do not follow the format are left out and the other entries are kept. The report given to
`ContentLineLoadOptions.OnReport` names such lines by their numbers, up to 100 places, and counts the rest. Set
`StrictParsing = true` to refuse the whole file instead. This example prints what was left out:

```csharp
using OfficeIMO;
using OfficeIMO.Email;

var options = new ContentLineLoadOptions {
    OnReport = report => {
        foreach (OfficeDiagnostic finding in report.Diagnostics) Console.WriteLine(finding.Message);
    }
};
using VCardDocument imported = VCardDocument.Load("export.vcf", options);
```

iCalendar temporal helpers retain `DATE`, floating, UTC, and `TZID`-local forms without resolving identifiers through
the host operating system. RRULE helpers parse and update known recurrence parts while retaining unknown parts.
Files are read as UTF-8, or as UTF-16 with a byte order mark; a `CHARSET` parameter of a vCard 2.1 property counts for that
property. Control characters are removed and reported. vCard 2.1, 3.0, and 4.0 syntax is supported, including groups, repeated properties, binary/data-URI values, RFC 6868
parameter escaping, legacy quoted parameters, and quoted-printable continuation. Validation reports conformance
issues; it does not erase vendor data. Legacy `.vcs` vCalendar files use the same preservation model, while validation
continues to report constructs that are not RFC 5545 iCalendar 2.0.

When an appointment or task is written as EML, it becomes a `text/calendar` iCalendar part. Contacts become vCard
attachments. Reminders become `VALARM`; task fields without a direct iCalendar property use valid `X-OFFICEIMO-*`
extensions so they survive an OfficeIMO EML/MSG/TNEF cycle while remaining ignorable to other calendar readers.
Reading those parts restores the corresponding typed model. Source calendar/vCard bytes are retained
while the projected model is unchanged; editing a projected item is blocked by default when regeneration could omit
unmodeled source properties. Meetings whose only attendee data is display text are also blocked because a valid
iCalendar `ATTENDEE` requires an address. Journal and sticky-note models remain lossless across MSG/TNEF, but have no
standard EML representation and therefore require an explicit non-blocking loss policy for EML output.

Properties that do not have a convenience field remain available through the typed `Mapi` property bag. The shared
`MapiKnownProperties` vocabulary covers the standard and Outlook named properties understood by OfficeIMO, while
custom named properties use the same strongly typed key contract:

```csharp
using OfficeIMO.Email;

using EmailDocument item = EmailDocument.Load("contact.msg");
string? displayName = item.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.DisplayName);

var customName = new MapiPropertyKey<string>(
    "CustomName",
    MapiPropertySets.PublicStrings,
    "CustomName",
    MapiPropertyType.Unicode,
    MapiPropertyType.String8);

string? customValue = item.Mapi.GetValueOrDefault(customName);
item.Mapi.Set(customName, "Retained with the artifact");
```

### Calendars and Outlook items

`IcsDocument.ToEmails` turns an ICS file into Outlook items for MSG or PST, one per event or task:

```csharp
using OfficeIMO.Email;

IReadOnlyList<EmailDocument> items = IcsDocument.Load("team.ics").ToEmails(new EmailItemImportOptions {
    OnReport = report => Console.WriteLine($"{report.Diagnostics.Count} remarks")
});
foreach (EmailDocument item in items)
    item.Save($"{Guid.NewGuid():N}.msg");
```

- A series and its changed occurrences become one item. `METHOD` decides whether an event is an appointment, a meeting
  request, a cancellation or a response. Journal entries and free/busy data are reported and not imported.
- If copying the calendar header for every item would dominate the output, the first successfully imported item keeps
  the full header. Later items keep only `METHOD` and `CALSCALE` from that header. Each item retains its event or task
  and the time zones it uses. The report includes `EMAIL_ICALENDAR_SHARED_HEADER` when the header is reduced.
- The `UID` is kept in the meeting identifiers Outlook uses, so a request, its updates, its cancellation and the
  responses stay together in both directions.
- `OutlookAppointment.Organizer` names the organizer when somebody else sent the message, such as a calendar service or
  the attendee who responds. Neither replaces the other, and `EMAIL_CALENDAR_ORGANIZER_IS_NOT_SENDER` names both.
  Outlook shows the sender "on behalf of" the organizer, whether or not the organizer knows about it.
- Outlook takes the recipients of a meeting message as its attendees. A recipient the calendar doesn't list as `ATTENDEE`
  blocks the conversion under the default policy.
- Time zone rules from Google, Exchange, Outlook, Zimbra and Apple calendars are read. Without a `VTIMEZONE`, the zone is
  looked up on the system by its identifier, by the identifier after a prefix such as `/example.org/`, or by the name that
  Outlook shows, such as `(UTC+01:00) Sarajevo, Skopje, Warsaw, Zagreb`. One that is still unknown is reported.
- All-day items use the date in their own time zone. A task with `VALUE=DATE` keeps its dates.
- Outlook keeps every changed occurrence between its neighbours, one a day. An occurrence that doesn't fit, `RDATE`, and
  rules Outlook has no pattern for block the conversion under the default policy. With `OfficeLossPolicy.Report` that
  occurrence is left out, and the diagnostic names it. A rule without a pattern, such as one with several `BYHOUR` values,
  is left out as a whole: the item then has only the first occurrence.
- Outlook ends every occurrence at the same clock time, while `DTEND` and `PT24H` give an exact length.
  `EMAIL_CALENDAR_SERIES_END_FOLLOWS_CLOCK` says as information when the clocks change during an occurrence.
  `DURATION:P1D` is a calendar day in both. A calendar made from an Outlook series lists such occurrences with their own
  end. A series without an end, or with more than 100 of them, can't list them: `EMAIL_ICALENDAR_SERIES_END_FOLLOWS_CLOCK`
  blocks that export under the default policy, and with `OfficeLossPolicy.Report` they end an hour earlier or later.
- An Outlook item has one reminder. It is taken from the first alarm that shows or plays something, and the others are
  reported. Outlook counts it in minutes: when the clocks change between a `TRIGGER:-P1D` and an occurrence of a series,
  `EMAIL_CALENDAR_REMINDER_IGNORES_CLOCK_CHANGE` says that this reminder is an hour off.
- A recurring task keeps its times in UTC. One with times in a time zone blocks the conversion under the default policy,
  because Outlook repeats a task by date and has no zone for it.
- An Outlook item has one subject and one text. Without a `SUMMARY` or `DESCRIPTION`, a calendar made from the item takes
  those of the message, and `EMAIL_CALENDAR_TEXT_FROM_MESSAGE` says so. An HTML description, `X-ALT-DESC`, becomes the
  HTML body of an imported item. The links of a description have to be in the text of the message too.
- An appointment made in code gets a `UID` that stays the same through MSG and PST. A series that only names its time zone
  gets the rules of that zone from the system.
- What an Outlook item can't hold is found by writing the calendar again from the item and comparing both: the
  occurrences, people, reminder, status and text. `EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE` names every difference and
  blocks the conversion under the default policy. An endless series is compared by its occurrences for more than two years
  after its last listed date, and then by its rule. Bookkeeping such as `CREATED`, and what Google, Exchange, Teams or
  Apple calendars repeat in properties of their own, is left out without a report. The link to an online meeting counts as
  repeated only when the item has it in its text or location. `EMAIL_CALENDAR_PLACE_COORDINATES_OMITTED` says as
  information that the coordinates Apple adds to a `LOCATION` are left out.

### Meeting messages

`EmailDocument.CreateMeetingRequest`, `CreateMeetingUpdate`, `CreateMeetingCancellation` and `CreateMeetingResponse` return drafts that you can change
before you save them. Nothing is sent.

- `CreateMeetingRequest` starts without recipients. To are required attendees and Cc optional ones; rooms have their own recipient kind.
  The meeting gets an `OutlookAppointment.Uid` unless you set one. The appointment you pass in is copied.
- `CreateMeetingUpdate` and `CreateMeetingCancellation` take the last request or update, also one loaded from EML, MSG or ICS, or the
  organizer's own calendar item. They keep the UID, organizer and attendees, raise `Sequence` by one, set a new time stamp and
  ask everybody to answer again. An update keeps the attachments and separate calendar files of other events. It leaves out
  the calendar of the old version, hidden attachments, detached signatures and pictures that its description doesn't show.
- Somebody who got the mail of a loaded request but isn't an attendee in its calendar is left out, because a recipient of the
  draft becomes an attendee. `EMAIL_COMPOSITION_RECIPIENT_OMITTED` says how many. Add them to the draft to invite them.
- With only the UID and sequence at hand, pass an appointment with that `Uid` and the next `Sequence` to `CreateMeetingRequest`.
- `CreateMeetingResponse` goes to the organizer and keeps the UID, `Sequence` and occurrence of the request. A diagnostic says when the
  request doesn't name the attendee.
- An update keeps the description of the meeting. Text of the old mail that isn't in its calendar is left out, because services
  write the old time there. Pass `text` to replace the description.
- An update keeps the link to join an online meeting, also when you pass `text`: unless the text or location has it, the update
  adds the link that the calendar (for example `CONFERENCE`) or the properties of an Outlook item declare. Without one it
  recognizes the join links of Teams, Zoom, Google Meet and Webex in the old text. A `text` with another join link replaces
  the old one, also in the location, where the name of a room stays, and is the link that later updates keep.
  The same happens on saving when you change `Body` of the draft, or of a loaded invitation, instead. A location you changed yourself stays as it is.
  `EMAIL_CALENDAR_JOIN_LINK_UNCLEAR` says when it still has the old link, or when it isn't clear which link the text means.
- Outlook often knows the organizer of a meeting only by an Exchange name. Loading the item finds the SMTP address in its list
  of people. The organizer isn't invited again, also when Outlook didn't mark the organizer in that list.
- A join link that Microsoft Safe Links or Proofpoint URL Defense rewrote counts as the link behind it. The calendar and an
  update with a new text get that link, because the rewritten one names the person who received the message. Nothing is opened.
- An occurrence of a series that was cancelled on its own has `STATUS:CANCELLED` in an exported calendar. A meeting request
  has no such state, so it leaves the occurrence out with `EXDATE`.
- A changed occurrence of a series keeps its own text in the calendar and in every update saved as EML or ICS. A new `text`
  replaces it, and `EMAIL_COMPOSITION_CALENDAR_DATA_OMITTED` says so. An MSG message gives every occurrence the text of the
  series. `EMAIL_OUTLOOK_OCCURRENCE_TEXT_NOT_REPRESENTED` names the occurrences and blocks the save under the default policy.
- Items that Outlook saves as MSG often have no meeting identifier, and attendees would take an update for a new meeting.
  `EMAIL_COMPOSITION_MEETING_IDENTIFIER_MISSING` reports it. Set `OutlookAppointment.Uid` to the `UID` of the invitation, which
  the ICS that Outlook saves also has.
- Other links the calendar has outside of its description, such as `URL` and `ATTACH`, are added to the text as well. An
  `EMAIL_COMPOSITION_CALENDAR_DATA_OMITTED` diagnostic names links that went with a replaced text, and calendar data that an
  appointment has no field for.
- An EML without a body gets an English text that says when and where the meeting takes place, for mail programs that show no
  calendar. The text isn't the description of the meeting.
- To cancel one occurrence of a series, add its date to `Recurrence.DeletedOccurrenceDates` in an update.

### Calendar occurrences

`IcsDocument.ExpandOccurrences` lists the occurrences of events, tasks and journal entries that overlap a time window:

```csharp
using OfficeIMO.Email;

IcsDocument calendar = IcsDocument.Load("team.ics");
IcsOccurrenceExpansionResult result = calendar.ExpandOccurrences(
    new DateTimeOffset(2026, 7, 1, 0, 0, 0, TimeSpan.Zero),
    new DateTimeOffset(2026, 8, 1, 0, 0, 0, TimeSpan.Zero),
    new IcsOccurrenceExpansionOptions { FloatingTimeZone = TimeZoneInfo.Local, MaxOccurrences = 500 });

foreach (IcsOccurrence occurrence in result.Occurrences) {
    string? summary = occurrence.Component.GetFirstProperty("SUMMARY")?.Value;
    Console.WriteLine($"{occurrence.StartInstant:g} - {occurrence.EndInstant:g} {summary}");
}

foreach (EmailDiagnostic diagnostic in result.Diagnostics)
    Console.WriteLine($"{diagnostic.Location}: {diagnostic.Message}");
```

- `RRULE` supports every frequency from `SECONDLY` to `YEARLY` and all `BY*` parts, with `RDATE` (including periods),
  `EXDATE` and `RECURRENCE-ID` changes, single or `RANGE=THISANDFUTURE`. Components that don't recur are returned once.
- `Start` and `End` keep the form the calendar uses. `StartInstant` and `EndInstant` place them in time. A `TZID` is
  read from the calendar's own `VTIMEZONE`, or from the system time zones when the calendar doesn't define it.
  `FloatingTimeZone` places dates and times without a zone; it defaults to UTC. An `RDATE`, `EXDATE` or
  `RECURRENCE-ID` time without a zone belongs to a series that has one and uses the zone of its `DTSTART`.
- A local time repeated when clocks go back is its first occurrence. One skipped when clocks go forward keeps the
  offset from before the change, so 02:30 becomes 03:30 that day. Set `OmitSkippedLocalTimes` to leave it out instead.
- Rules repeat by the local clock, `HOURLY` and shorter ones included, so the second pass of a repeated hour has no
  occurrences of its own.
- `MaxOccurrences` keeps the earliest occurrences and `MaxCandidates` ends rules that never match. `Truncated` is then
  true and a diagnostic names the limit.
- Cancelled occurrences are returned with `IsCanceled` set.
- `Diagnostics` lists what could not be expanded, such as unknown time zones, invalid rules, `EXRULE` and calendar
  scales other than Gregorian.

## RTF bodies

`EmailBody.Rtf` contains the byte-preserving RTF source decoded from `PidTagRtfCompressed`. The MSG and TNEF writers serialize an assigned RTF body with the MS-OXRTFCP compression format, and the reader accepts both the `LZFu` and `MELA` forms.

RTF syntax editing and semantic conversion belong to `OfficeIMO.Rtf`. Generate RTF through that package when the source contains characters that need RTF escapes. `OfficeIMO.Reader` will route an RTF-only email body through the registered `OfficeIMO.Reader.Rtf` handler; without that optional adapter, it preserves the RTF source and reports the fallback explicitly.

## Protected messages

`EmailDocument.Protection` detects opaque and clear-signed S/MIME plus signed or encrypted OpenPGP/MIME wrappers. It
retains the original artifact bytes automatically, including Outlook's complete outer `multipart/signed` attachment
for `IPM.Note.SMIME.MultipartSigned`. `message.Security` creates and verifies clear/opaque S/MIME, creates and decrypts
EnvelopedData, and signs before it encrypts, all through the security provider you pass. With an OpenPGP provider it verifies
and decrypts OpenPGP. It also checks DKIM and ARC transport signatures; both are described below.
Writing an unchanged protected document in its source format emits those bytes verbatim; an edited or cross-format
write is blocked by default because regenerating the wrapper would invalidate its cryptographic meaning.

```csharp
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Email;
using OfficeIMO.Security;

// Certificates with a private key, from a file, a certificate store or a smart card.
string? password = Environment.GetEnvironmentVariable("CERTIFICATE_PASSWORD");
using X509Certificate2 recipient = X509CertificateLoader.LoadPkcs12FromFile("recipient.pfx", password);
using X509Certificate2 signingCertificate = X509CertificateLoader.LoadPkcs12FromFile("sender.pfx", password);

EmailDocument protectedMessage = EmailDocument.Load("message.eml");
IOfficeSecurityProvider security = OfficeSecurityProvider.Default;

EmailSmimeVerificationResult verified = protectedMessage.Security.Verify(security);
if (verified.IsValid) {
    Console.WriteLine(verified.SignedContent?.Subject);
}

EmailSmimeDecryptionResult decrypted = protectedMessage.Security.Decrypt(recipient, security);
if (decrypted.IsDecrypted) {
    Console.WriteLine(decrypted.DecryptedContent?.Body.Text);
}

EmailSmimeProcessingResult processed = protectedMessage.Security.DecryptAndVerify(recipient, security);
Console.WriteLine($"Decrypted: {processed.Decryption.IsDecrypted}, valid signature: {processed.Verification?.IsValid}");

using var outgoing = EmailDocument.Create().Subject("Protected report");
outgoing.Body.Text = "Attached report details";

EmailSmimeCreationResult signed = outgoing.Security.Sign(
    signingCertificate,
    security,
    EmailSmimeSignatureMode.ClearSigned);
File.WriteAllBytes("signed.eml", signed.Message);

EmailSmimeCreationResult encrypted = outgoing.Security.SignAndEncrypt(
    signingCertificate,
    new[] { recipient },
    security);
File.WriteAllBytes("signed-and-encrypted.eml", encrypted.Message);
```

Certificate/key discovery is intentionally not implicit. Verification accepts caller trust/revocation policy through
`CmsVerificationOptions` and applies the S/MIME email-signing certificate purpose, including the standard
email-protection EKU; creation and decryption require explicitly supplied certificates and a provider. The original
protected document is never mutated, and the decrypted/signed projection is returned separately. Detached verification first
uses the exact retained MIME bytes and, only when necessary, retries the standard CRLF canonical form used by S/MIME
mail clients; `SignedMimeEntity` still exposes the original bytes and a structured diagnostic records the fallback.
Results name the concrete provider and project signer identity, chain-building, revocation, timestamp, and offline-policy
status into stable email diagnostic codes. `DecryptAndVerify` always decrypts the outer layer before it verifies the inner signature,
while an unparseable protected entity remains available as retained bytes plus diagnostics.
On .NET 8 and later, the Security provider decrypts RSA PKCS#1/OAEP with AES-CBC through the supplied
platform key handle without exporting private parameters. Keychain identity selection remains caller-owned.
Other envelope profiles and older targets require an exportable RSA key and report
`EnvelopePrivateKeyNotExportable` when export is unavailable.


## DKIM and ARC verification

`message.Security.VerifyDkimAsync` checks every DKIM-Signature (RFC 6376) over the exact received bytes: simple and relaxed
canonicalization, oversigned `h=` lists, body hashes, `rsa-sha256` and `ed25519-sha256` (RFC 8463). `rsa-sha1` and
RSA keys under 1024 bits are refused with a `Policy` result (RFC 8301). `VerifyArcAsync` validates the ARC chain
(RFC 8617): complete instance sets, `cv=` values, the newest ARC-Message-Signature and every ARC-Seal.

OfficeIMO does not query DNS. Supply the `selector._domainkey.domain` TXT records through `IEmailDkimKeyResolver`
(`EmailDkimStaticKeyResolver` holds a fixed set) and the signature math through `IOfficePublicKeySignatureVerifier`,
which `OfficeSecurityProvider` from `OfficeIMO.Security` implements. Load messages with `EmailLoadOptions.PreserveRawSource`:
without its original bytes, or after a change, a message throws `InvalidOperationException` instead of a failed result.
When you have the bytes and need no message, as on a mail server, pass them to `EmailDkim.VerifyAsync` or `EmailArc.VerifyAsync`.

```csharp
using OfficeIMO.Email;
using OfficeIMO.Security;

EmailDocument message = EmailDocument.Load("received.eml", new EmailLoadOptions { PreserveRawSource = true });
var keys = new EmailDkimStaticKeyResolver()
    .Add("selector1", "example.com", "v=DKIM1; k=rsa; p=MIIBIjANBgkq...");

EmailDkimVerificationResult dkim = await message.Security.VerifyDkimAsync(keys, OfficeSecurityProvider.Default);
foreach (EmailDkimSignatureResult signature in dkim.Signatures) {
    Console.WriteLine($"{signature.Domain}: {signature.Result} {signature.FailureReason}");
}

EmailArcVerificationResult arc = await message.Security.VerifyArcAsync(keys, OfficeSecurityProvider.Default);
Console.WriteLine(arc.Status);
```

Every result is typed and nothing throws for hostile input. Anything malformed or ambiguous, such as two TXT records
for one selector, never passes. Signatures with an `l=` body length limit are evaluated but carry a warning and
`UnsignedBodyBytes`; set `EmailAuthenticationOptions.RejectBodyLengthLimit` to refuse them. Temporary key lookup
failures report `TempError` (DKIM) or `NotVerified` (ARC), never a failure or a pass. Bare LF line endings from files
saved on disk are treated as CRLF and reported in the diagnostics.

## Explain a message

`message.ExplainAsync` works for a loaded EML or MSG message and for a store item. It describes how it travelled, what
authenticates it and what stands out. It works offline, changes nothing and never says whether a message is safe: every
finding is an observation with a stable code, a severity, a sentence in plain language and its evidence.

```csharp
using OfficeIMO.Email;
using OfficeIMO.Security;

EmailDocument message = EmailDocument.Load("received.eml", new EmailLoadOptions { PreserveRawSource = true });
EmailExplanation explanation = await message.ExplainAsync(new EmailExplanationOptions {
    HtmlInspector = new EmailHtmlInspector(),                 // OfficeIMO.Email.Html: links and hidden text in HTML
    KeyResolver = new EmailDkimStaticKeyResolver()            // your DKIM and ARC keys
        .Add("selector1", "example.com", "v=DKIM1; k=rsa; p=MIIBIjANBgkq..."),
    SignatureVerifier = OfficeSecurityProvider.Default        // OfficeIMO.Security
});

foreach (EmailDeliveryHop hop in explanation.Delivery.Hops)
    Console.WriteLine($"{hop.From} -> {hop.By}: {hop.Delay}");
foreach (EmailFinding finding in explanation.Findings)
    Console.WriteLine($"{finding.Severity} {finding.Code}: {finding.Message}");
foreach (EmailExplanationCoverage area in explanation.Coverage.Where(area => area.Status != EmailExplanationStatus.Completed))
    Console.WriteLine($"{area.Area}: {area.Message}");
```

All options are optional. `Coverage` names each area that was checked only partly or not at all, such as an HTML body
without an `HtmlInspector` or a message above a limit, so an empty list of findings is never mistaken for a full check.
The result serializes with `System.Text.Json`.

`EmailFinding.Basis` keeps three kinds of evidence apart:

- `VerifiedHere`: a signature was checked in this call with your keys. It needs an unedited EML message loaded with
  `PreserveRawSource`.
- `HeaderClaim`: an `Authentication-Results` field states it. Anyone can add such a field, so trust it only from your own
  mail server.
- `MessageContent`: read from the message itself. The delivery path is of this kind too, because a sender can add
  `Received` fields.

| Codes | What they report |
| --- | --- |
| `EMAIL_DELIVERY_NO_PATH`, `EMAIL_DELIVERY_DATE_MISSING`, `EMAIL_DELIVERY_DATE_INVALID`, `EMAIL_DELIVERY_DATE_ORDER`, `EMAIL_DELIVERY_SLOW_HOP` | Missing path, unreadable or contradicting dates, and hops slower than `SlowHopThreshold` |
| `EMAIL_AUTH_CLAIM_FAILED` | A header field states that a check failed elsewhere; information for SPF and DKIM when every DMARC statement of the same server is a pass that names no domain but the author's. Equal statements are one finding |
| `EMAIL_AUTH_DKIM_NONE`, `EMAIL_AUTH_DKIM_PASSED`, `EMAIL_AUTH_DKIM_FAILED`, `EMAIL_AUTH_DKIM_NOT_VERIFIED`, `EMAIL_AUTH_DKIM_PARTIAL_BODY`, `EMAIL_AUTH_DKIM_OTHER_DOMAIN` | DKIM signatures checked here, and whether they belong to the author's domain |
| `EMAIL_AUTH_ARC_PASSED`, `EMAIL_AUTH_ARC_FAILED`, `EMAIL_AUTH_ARC_NOT_VERIFIED`, `EMAIL_AUTH_CLAIM_CONFLICT` | ARC chain checked here, and header fields that contradict the DKIM result |
| `EMAIL_SENDER_FROM_MISSING`, `EMAIL_SENDER_MULTIPLE_FROM`, `EMAIL_SENDER_REPLY_TO_DIFFERS`, `EMAIL_SENDER_SENDER_DIFFERS`, `EMAIL_SENDER_RETURN_PATH_DIFFERS`, `EMAIL_SENDER_NAME_HAS_OTHER_ADDRESS` | Sender fields that disagree, and display names that contain another address |
| `EMAIL_SENDER_HOST_MIXED_SCRIPT`, `EMAIL_SENDER_HOST_INTERNATIONAL`, `EMAIL_LINK_HOST_MIXED_SCRIPT`, `EMAIL_LINK_HOST_INTERNATIONAL` | Host names that mix alphabets or use international characters |
| `EMAIL_LINK_TEXT_HOST_DIFFERS`, `EMAIL_LINK_IP_HOST`, `EMAIL_LINK_CREDENTIALS` | Links whose text names another host, that open an IP address (information for private network addresses), or that have a user name before the host. Microsoft Safe Links and Proofpoint URL Defense links are decoded offline and judged by their destination. Mimecast links hold only a key, so they are recognized and never decoded. When a link cannot be decoded, the coverage says so |
| `EMAIL_HTML_HIDDEN_TEXT` | Text a reader does not see; a warning when it reads like instructions to a program or an assistant |
| `EMAIL_ATTACHMENT_EXTENSION_MISMATCH`, `EMAIL_ATTACHMENT_TYPE_MISMATCH`, `EMAIL_ATTACHMENT_DOUBLE_EXTENSION`, `EMAIL_ATTACHMENT_EXECUTABLE`, `EMAIL_ATTACHMENT_MACRO_CAPABLE`, `EMAIL_ATTACHMENT_HAS_MACROS` | Attachments whose content, name and declared type disagree, and files that can run code |
| `EMAIL_REPORT_DELIVERY_STATUS`, `EMAIL_REPORT_DISPOSITION`, `EMAIL_REPORT_FEEDBACK` | The message is a delivery report, a read receipt or an abuse report |

A mailing list that replaces the author in `From` lowers the reply finding to information when the list fields name the
`From` address as the list; the display name finding also needs ` via ` in the name, or the named address in `Reply-To`,
`X-Original-From` or `X-Original-Sender`. Senders can write those fields, so the findings stay listed. A `.com` name,
common for attached messages named after their subject, counts as a program unless the content has no recognized format,
is read completely within the limit as UTF-8 or ASCII text and no document extension precedes it, as in `invoice.pdf.com`.
Every other program extension counts whatever type the message declares. A script saved as `.txt`, `.md` or `.log` with no
executable declared type is a text file.

Ordinary mail produces findings too. Newsletters hide preview text, link-tracking services make link text and target
differ, and mail services send with their own return path. Content is recognized by its signature for common document,
archive, picture and program formats. Excel files are searched for VBA macros, not for Excel 4.0 macro sheets. Encrypted or opaque-signed content and `winmail.dat` are not opened, and the coverage says so. VBA macros are searched for in Open XML files and in Word and Excel files
since Office 97. For other formats that can hold macros, embedded files and files inside archives, the coverage says that they were
not searched. Attached messages are explained only when you pass their `EmbeddedDocument`.

## Read delivery reports, read receipts and abuse reports

`EmailReport.TryRead` reads the machine-readable part of a report message: delivery status (RFC 3464), read receipts
(RFC 8098) and abuse reports (RFC 5965).

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("undelivered.eml");
if (EmailReport.TryRead(message, out EmailReport? report) && report!.DeliveryStatus is { } delivery) {
    foreach (EmailDeliveryStatusRecipient recipient in delivery.Recipients)
        Console.WriteLine($"{recipient.FinalRecipient?.Value}: {recipient.Action} {recipient.Status} {recipient.DiagnosticCode?.Value}");
}
```

`Disposition` and `Feedback` hold the other two kinds, and `OriginalHeaders` the headers of the message the report is
about when it includes them. Each report also keeps all its fields in order, including extensions. Reports are as easy to
forge as any other message.

Some Exim bounces have no report part. An automatically sent message with an `X-Failed-Recipients` field is read as a
delivery status with `Source` set to `Header`: it names the failed recipients, without status or diagnostic code. Outlook's own non-delivery items, which hold MAPI properties instead of a report part, are not read.

## OpenPGP

`message.Security.Verify` with an OpenPGP key set checks PGP/MIME `multipart/signed` messages (RFC 3156) over the exact bytes of the signed part, and
inline cleartext-signed bodies. `message.Security.Decrypt` opens `multipart/encrypted` messages and inline armored messages,
then verifies signatures inside the encryption, either combined with it or as a nested `multipart/signed` entity.
`EmailDocument.Protection.InlinePgp` reports an armored block at the start of a plain-text body; inline blocks travel in
the text, so they do not make the message `IsProtected`.

Keys are only those you pass in `OfficeOpenPgpKeySet`. Nothing reads a GnuPG keyring, agent or key server.
`OfficeSecurityProvider` from `OfficeIMO.Security` implements `IOfficeOpenPgpProvider` with BouncyCastle.

```csharp
using OfficeIMO.Email;
using OfficeIMO.Security;

EmailDocument message = EmailDocument.Load("encrypted.eml");
var keys = new OfficeOpenPgpKeySet(
    publicKeys: new[] { File.ReadAllBytes("alice.asc") },
    secretKeys: new[] { File.ReadAllBytes("bob-secret.asc") },
    passphraseProvider: keyId => Environment.GetEnvironmentVariable("PGP_PASSPHRASE")?.ToCharArray());

EmailPgpDecryptionResult decrypted = message.Security.Decrypt(OfficeSecurityProvider.Default, keys);
if (decrypted.IsDecrypted) {
    Console.WriteLine(decrypted.DecryptedContent?.Body.Text);
    Console.WriteLine(decrypted.IsSignatureValid);
}
```

Results are typed rather than thrown. By default, encrypted data without a modification detection code is refused and
altered data never releases plaintext; setting `OfficeOpenPgpOptions.AllowMissingIntegrityProtection` releases such data
without that guarantee. By default, MD5, SHA-1 and RIPEMD-160 signatures and RSA/DSA keys under 2048 bits are reported
as weak; `AllowWeakHashAlgorithms` and `MinimumKeyBits` relax that policy. Revoked or expired keys and signing subkeys
without verified binding and primary-key-binding signatures never count as valid; revocations and expiry are taken only
from signatures that verify, and copies of the same certificate are merged. User IDs are reported as claims; deciding whether to
trust a signer stays with the caller. Version 4 keys and signatures (RFC 4880) are covered, including Ed25519 and
Curve25519 keys. RFC 9580 version 6 keys, signatures and AEAD-encrypted data are reported as unsupported, as are
password-only encrypted messages.

## Mailbox stores and store-backed content

PST, OST, Outlook for Mac OLM, Zimbra TGZ, and Apple Mail EMLX containers are included in `OfficeIMO.Email`. The Store APIs yield ordinary `EmailDocument` instances while preserving folder paths, store metadata, diagnostics, and bounded attachment behavior.

`EmailStore.IsPstPasswordProtected` and `EmailStoreInspectionReport.IsPstPasswordProtected` expose the PST header's password-protection state. PST uses a checksum-based access deterrent, not cryptographic content encryption; these properties do not claim confidentiality or decrypt content.

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStoreItemReference firstReference = session.EnumerateItems().First();
EmailDocument firstMessage = session.ReadItem(firstReference).Document;
```

`session.AnalyzeArchive()` returns read-only folder and UTC month distributions, large attachment metadata and
semantic duplicate candidates. It projects bounded bodies, recipients and attachment metadata; it does not request
attachment payloads or embedded-item content. Matching candidates can contain different attachment bytes and
unloaded properties, so the report does not establish duplicate equality or select mail for deletion.

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailArchiveAnalysisReport analysis = session.AnalyzeArchive(
    new EmailArchiveAnalysisOptions { MaxItems = 10_000, MaxLargeAttachments = 25 });
Console.WriteLine($"Scanned {analysis.ItemsScanned}; exhausted references: {analysis.ExhaustedSelectedReferences}");
Console.WriteLine($"Candidate groups: {analysis.DuplicateCandidateGroupCount}");
```

The report rechecks a SHA-256 of the complete persisted source. That source hashing performs I/O even though
attachment payloads are not decoded for analysis. `OpenSnapshot` can reuse its owned snapshot fingerprint.
Header-only and potentially partial local items are excluded from candidate matching. Scan limits, failed analyses,
source warnings, omitted distribution buckets, omitted candidate IDs/groups and diagnostic totals remain explicit.
`ExhaustedSelectedReferences` describes the session's regular-reference enumeration; it does not prove that a
damaged source catalog includes every original item. Failed analysis can occur after an item was projected.
`EstimatedCandidateDeclaredBytes` uses available item size declarations and excludes the largest member in each
candidate group. It is neither verified duplicate savings nor a physical PST compaction estimate. No archive is changed.

Long-running PST/OST/OLM/EMLX/Mbox/mail-directory migrations can opt into an atomic checkpoint. The checkpoint binds
the exact source byte fingerprint, bounded source catalog, destination, conversion options, writer state, item provenance,
and verification journal. Resume rejects changed sources or options instead of silently continuing against different data:

```csharp
using OfficeIMO.Email.Store;

var options = new EmailStorePstExportOptions {
    CheckpointPath = "migration.checkpoint",
    CheckpointInterval = 500,
    KeepCheckpoint = true,
    VerifyAfterWrite = true
};

using EmailStore source = EmailStore.Open("source-mail");
EmailStorePstExportReport migration = source.SaveAsPst("destination.pst", options);
Console.WriteLine($"Loss reported: {migration.HasLoss}; resumed: {migration.WasResumed}");
Console.WriteLine($"Inspected {migration.ItemsScanned}; converted {migration.ItemsWritten}");
```

Attachment streams remain bounded and operation-scoped. A requested verification manifest records keyed fingerprints,
ordinals, outcomes, and difference-path tokens without subjects, addresses, message content, filenames, or store IDs.
Set `KeepCheckpoint = false` when an interrupted migration must not retain its writer-owned staging files.

When converting an OST, an item explicitly marked as header-only is reported as an omission in PST, mbox,
and Maildir output. The conversion publishes that result unless `LossPolicy` is `Fail`. An item marked for download whose local completeness is unclear gets an informational diagnostic.
Semantic verification compares the data available in the local source with the output. To include more mailbox
content, let Outlook finish downloading it and use an updated copy of the OST.

### Search checkpoints, snapshots and maintenance

Store and address book search checkpoints are versioned values bound to a complete-source SHA-256 and the exact query. A checkpoint saved by a version before 4.1 is refused with a message that says so. Persist the checkpoint's `Value`, parse it after restart, and expect resume to fail closed if the source bytes or query changed. Creating a durable checkpoint intentionally reads the complete selected source to establish that identity.

`EmailStore.Search` returns lightweight summaries and says whether the scan and the results are complete. With `Terms` it also returns the matched fields and a snippet.
Each text match also exposes `ResumeAfter`, a checkpoint immediately after that item; consumers
returning only a prefix of a batch can resume there without losing the remaining matches.

For repeated queries over one store file, use `EmailStore.OpenSnapshot(path)` or its stream overload.
The session makes a bounded private copy and hashes it while copying, then reuses the complete-source SHA-256
for queries and checkpoints. Caller-side changes after opening cannot change the snapshot's results.
Keep the original source stable while it is copied and dispose the session to remove its temporary file.
Opening a new snapshot still validates checkpoints against the newly copied bytes; ordinary sessions continue
to check the source before and after durable queries. Directory sessions are live catalogs: durable queries verify file membership, logical folders, and source content before and after scanning. A changed catalog requires reopening; directory snapshots are not implemented.

`EmailStore.PlanMaintenance` is read-only and source-bound. It returns `CompleteInspection` rather than `None` whenever item, recovery, structural page, block, or byte bounds leave evidence incomplete, or when requested structural verification is unsupported for the source format. Executable repair remains a separate operation through recovery export, PST compaction, or PST split planning; OfficeIMO never repairs the opened source in place and rewrite paths require semantic post-verification.

### Converting whole mailboxes

`SaveAsMboxTree`, `SaveAsMaildirTree` and `SaveAsZimbraArchive` turn any store into an mbox tree, a Maildir tree or a
Zimbra TGZ archive. Messages stream one at a time through the same writers the export APIs use, so
memory stays bounded for large stores. The output is staged beside the destination and moved into place at the end; the
destination must not exist yet or, for the two trees, must be an empty directory.

```csharp
using OfficeIMO.Email.Store;

using EmailStore mailbox = EmailStore.Open("archive.pst");
EmailStoreFolderExportReport converted = mailbox.SaveAsMboxTree("archive-mbox");

foreach (EmailStoreExportFolder folder in converted.Folders) {
    Console.WriteLine($"{folder.Name}: {folder.ItemsWritten} written, {folder.ItemsFailed} failed");
}
Console.WriteLine($"Committed: {converted.IsCommitted}; loss reported: {converted.HasLoss}");
```

Mbox output writes one `mbox` file per folder inside nested `Name.mbox` directories, which keeps the folder tree
(empty folders included) and can be reopened with `EmailStore.Open`. Read, answered, flagged and deleted
state is written as `Status` and `X-Status` headers in mbox and as `:2,` suffixes in Maildir, and dates travel with
the messages. Windows does not allow `:` in file names, so a Maildir written there keeps that state in its export
manifest. OfficeIMO restores it when it reads the directory; other Maildir programs show the messages as new. With
`WriteManifest = false` the state counts as a loss. The received time of a Maildir message is the time of its
file, as other mail programs expect, and the manifest keeps the exact value. A message without one gets its own date as
the file time, which `EMAIL_STORE_MAILDIR_RECEIVED_TIME_FROM_DATE` lists when there is no manifest. Without any date the
file is from 1970, which OfficeIMO reads as no time. When a directory comes from another program, a `Received` header
in the message goes first, then the file time, but never later than the delivery time in the file name. By default the
conversion commits what the destination can hold and lists every loss in the report. With `OfficeLossPolicy.Fail`, any loss discards the staged output and throws
`OfficeConversionException` with that report. A store that has the original messages gets them copied. From other stores messages are
written again, so their DKIM and ARC signatures are removed and reported rather than left invalid.

Directories keep the folder names, except for characters that Windows, macOS or Linux does not allow, reserved device
names, dots and spaces at the ends, and names over 80 characters. `EMAIL_STORE_EXPORT_FOLDER_RENAMED` lists each folder
that got another name. Exports that write a manifest also write `officeimo-email-store-folders.tsv` with the original
name and role of every folder, and OfficeIMO restores both when it opens the directory, so a PST made from it has its
default folders again. In that file `\t`, `\r`, `\n` and `\\` stand for a tab, the two line breaks and a backslash in a
name. `EMAIL_STORE_EXPORT_FOLDER_NOT_IN_MANIFEST` lists a folder whose name is too long for it. An mbox tree has no
manifest, so there the changed names stay.

### Large stores

Reading more items does not use up the reader limits of a session. `MaxNodes` covers one lookup or one pass over an
index, and `MaxTotalAttachmentBytes` one item with its nested messages. Exports, conversions, merges and analysis read one item at a time, so they work for stores of any
size. `MaxItems` covers the list of items that opening the store makes, in every format but PST and OST.

One thing does add up: attachments read with `PreferStreamingAttachmentContent` from anything but a PST or OST stay in
temporary files until the session closes, also when a progress callback of an export reads them. These files share the `MaxTotalAttachmentBytes` limit
with the item that a running export reads and belong to at most `MaxItems` items. To read the same items again and again, open a
new session.

Operations that read many messages compare a whole mbox, OLM or DBX file at the start and at the end instead of around
every message. When it changed in between, conversions, merges, splits and exports to a single file publish nothing and
throw, a merge also with `ContinueOnSourceError`. `SaveAsMessages` and `SaveAsMailDirectory` write one file per message
as they go, so they return their report with the error `EMAIL_STORE_EXPORT_SOURCE_CHANGED`: `HasErrors` is set, `Entries`
lists the written files, and these can hold changed content. A PST, OST or NSF is not compared as a whole. These exports
check its length and last write time after the last message, and other operations do not check it, so work on a copy of a
store that is in use.

### Zimbra TGZ exports

`EmailStore.Open` reads the archive that Zimbra creates when a mailbox is exported (`.tgz`, or the same content as a
plain `.tar`):

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("ann@example.com.tgz");

foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
    EmailDocument document = session.ReadItem(reference).Document;
    Console.WriteLine($"{document.OutlookItemKind}: {document.Subject}");
}
```

Folders, messages, chats, contacts with photos, contact groups, appointments and tasks come from the item files and their
`.meta` descriptions, with read, answered, forwarded, flagged and draft state, tags as categories, and received and changed
dates. Files attached to a changed occurrence are listed on its series. Contact fields without an Outlook counterpart stay in `Properties` as `Zimbra:Contact:<name>`. An export made
without `.meta` files opens too; the archive then supplies only folders, dates and the read state, and Zimbra marks many
flagged or answered messages as unread there. Documents, notes and
wiki pages are skipped and counted in the session diagnostics. An archive that is damaged or cut off keeps the items before
the damage. Opening unpacks the archive once into a private temporary file, bounded by the `MaxArchive*` options.

To create an archive for Zimbra's import, export any store:

```csharp
using OfficeIMO.Email.Store;

using EmailStore mailbox = EmailStore.Open("archive.pst");
EmailStoreFolderExportReport zimbra = mailbox.SaveAsZimbraArchive("mailbox.tgz");
Console.WriteLine($"{zimbra.ItemsWritten} written, {zimbra.ItemsFailed} failed, loss reported: {zimbra.HasLoss}");
```

It holds messages as EML, contacts as vCard, and appointments and tasks as iCalendar files in folder paths, without `.meta`
files. Zimbra takes only the date and the read state of a message from such an archive, so tags and other flags are
reported as a loss, as is a date outside the years 1970 to 2242. Contact groups, journals and notes are not written.

The format comes from Zimbra's published server source. Reading is tested with generated archives and with four exports
that Zimbra published from its own test servers, made between 2011 and 2016. No written archive has been imported into a Zimbra
server yet, so try the import with a test account first.

### Import a FastTransfer message into a PST

Use `FastTransferMessage.Load` with a single framed MS-OXCFXICS message from concatenated transfer buffers.
`AddFastTransferItem` writes its MAPI properties, recipient rows, attachments, and embedded messages to a Unicode PST.
Use `ToEmailDocument()` when you need the common message projection.

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using var source = File.OpenRead("message.fts");
FastTransferMessage message = FastTransferMessage.Load(source);
using var writer = EmailStorePstWriter.Create("transfer.pst");
EmailStoreFolderId folder = writer.AddFolder("Imported");
writer.AddFastTransferItem(folder, message);
writer.Complete();
```

The reader enforces byte, value, element, and depth limits by default. Set `String8CodePage` to the source connection's
code page for unlabelled String8 values. The PST writer stores their decoded text as Unicode.
This input format is the documented
[MS-OXCFXICS message structure](https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxcfxics/24efaecc-0431-4276-9c14-17f478b04fd5).
Microsoft Graph [documents its mailbox export stream as opaque](https://learn.microsoft.com/en-us/graph/api/mailbox-exportitems?view=graph-rest-1.0).
See the [email support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md) for the import scope.

### Verified migration to Thunderbird

The [Outlook PST to Thunderbird workflow](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Email/Store/README.md#migrate-an-outlook-pst-to-thunderbird)
creates a Thunderbird Local Folders archive with source-bound checkpoints, a
loss policy, and a verification manifest. The same workflow is available in
the .NET API, the OfficeIMO CLI, and PSWriteOffice.

### Thunderbird summaries

Thunderbird keeps a Mork summary (`.msf`) beside each mbox folder. `ThunderbirdSummary.Load` reads it without
Thunderbird and returns the folder info and one typed row per message:

```csharp
using OfficeIMO.Email.Store;

ThunderbirdSummary summary = ThunderbirdSummary.Load("Inbox.msf");
Console.WriteLine($"{summary.FolderInfo?.Name}: {summary.FolderInfo?.MessageCount} messages");
foreach (ThunderbirdSummaryMessage message in summary.Messages) {
    Console.WriteLine($"{message.Key} {message.Date:u} {message.Sender} {message.Subject} read={message.IsRead}");
}
```

Parsing is bounded by `ThunderbirdSummaryLoadOptions`; malformed data raises `OfficeInvalidFileException` with the byte offset
and line. A trailing transaction group without an end marker, left by an interrupted write, is ignored and reported
as a `THUNDERBIRD_SUMMARY_GROUP_INCOMPLETE` warning in `summary.Diagnostics`, so check the diagnostics when a
complete summary matters. The summary is an index only: message bodies stay in the sibling mbox file.

### Outlook Express DBX

Open one Outlook Express message folder or open `Folders.dbx` by path to import
the local folder hierarchy. Keep the referenced mailbox files beside the catalog.
Folder names and parent links come from the catalog. An unavailable referenced
mailbox is reported separately from an empty folder.

```csharp
using OfficeIMO.Email.Store;

using EmailStore source = EmailStore.Open("Mail backup/Folders.dbx");
EmailStoreExportReport export = source.SaveAsMessages("Exported EML");
foreach (EmailStoreExportEntry entry in export.Entries) {
    Console.WriteLine(entry.DestinationPath);
}
```

Open a standalone message database such as `Inbox.dbx` from a path or a readable
seekable stream. Use `EmailStore.OpenSnapshot` for repeated metadata
searches or EML export from a standalone DBX file. It copies the source into
private temporary storage once and reuses that stable copy. Keep the original
source stable until snapshot capture returns. `Folders.dbx` uses the live
path-based catalog and sibling validation.

DBX import reads indexed local RFC messages and their MIME attachments. It
supports Windows-1252 catalog names and reports malformed indexes and fragment
chains. EML export serializes the projected message. DBX writing, deleted-item
carving, remote account recovery, and earlier Outlook Express mailbox formats
are outside this profile.

Native DBX original subject, importance and representable declared message size
fill the existing typed metadata. MIME importance takes precedence over the
native priority. Declared size is a source hint and never controls message
admission, which uses the actual fragment lengths. Native strings retain the
Windows-1252 qualification. Native subject text shares the selected read's
decoded-property budget with MIME content.

Native DBX received times fill missing MIME arrival metadata. An existing MIME
`Received` timestamp takes precedence. Directory export appends `ReceivedAtUtc`
to the preservation manifest, retaining arrival metadata beside EML files.
EMLX metadata stores whole-second arrival times. With the manifest disabled,
export reports an omitted arrival time or loss of sub-second EMLX precision.

### HCL Notes and Domino NSF

Read the mail, calendar, tasks and contacts of a local Notes or Domino database without Notes installed. The Notes
folders are store folders, and the usual session operations apply: search, single-item reads, export to EML or MSG, and
conversion to PST, Zimbra or mbox.

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore source = EmailStore.Open("mail/jdoe.nsf");
foreach (EmailStoreItemReference reference in source.EnumerateItems()) {
    EmailStoreItemSummary summary = source.ReadSummary(reference);
    Console.WriteLine($"{summary.SentAt:u} {summary.From} {summary.Subject}");
}
EmailStoreExportReport report = source.SaveAsMessages("Exported EML");
Console.WriteLine($"{report.ItemsWritten} messages exported, {report.ItemsFailed} failed");
foreach (EmailDiagnostic diagnostic in source.Diagnostics) Console.WriteLine(diagnostic.Message);
```

Internet mail is rebuilt from its stored header fields and MIME parts. Notes rich text becomes plain text and basic
HTML with character styles, lists, tables, web links and pictures. Attachments are returned with their original
bytes. A sender or recipient that only has a Notes name, such as `Jane Doe/Example`, has a display name and no address.

A Notes message can be in several folders. It is listed once, so that an export has it once: in the trash or junk
folder, otherwise in the first folder of the user by name, otherwise in the inbox if it is there.
`Document.Properties["Nsf:Folders"]` has the paths of all its folders as a `string[]`. Notes keeps no list for sent mail
and drafts, so those are recognised by their fields, as the Notes views do. A message that is in no folder and is neither
sent mail nor a draft is listed in a folder with the name of the database. A folder whose contents cannot be read is reported, and its messages are listed elsewhere.

Calendar entries, tasks, contacts and groups are items of their own kind, in the folders Calendar, Tasks and Contacts.
Check `Document.OutlookItemKind`, or search for one kind with `EmailStoreQuery.ItemKind`:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore source = EmailStore.Open("mail/jdoe.nsf");
foreach (EmailStoreItemReference reference in source.EnumerateItems()) {
    EmailDocument item = source.ReadItem(reference).Document;
    if (item.OutlookItemKind == OutlookItemKind.Appointment) item.ToCalendar().Save($"{reference.Id.Value.Replace(':', '-')}.ics");
    if (item.OutlookItemKind == OutlookItemKind.Contact) item.ToVCard().Save($"{reference.Id.Value.Replace(':', '-')}.vcf");
}
```

A repeating entry is one item. Notes stores its dates, and the reader gives it a rule only when the rule has exactly
these dates. Moved and changed occurrences and excluded dates are kept. Invitations, updates, cancellations and answers
in the mail have their meeting. Group members get an address only from a contact in the same database. Meetings whose
attendees only have Notes names keep the names, but a calendar file cannot hold them, so `ToCalendar()` stops at that
loss unless `LossPolicy` is `Report`.

The reader supports the file versions (on-disk structure) 43 and 52, the defaults of Notes and Domino 9 and of 10 to
14.5. It also reads the optional versions 53 and 55, which were checked only on application databases, not on mail;
a diagnostic says so. Other versions and encrypted databases are refused with an error that says why. The read
state and journal entries are not read. Encrypted messages, attachments kept outside the database and messages
whose text is only in a form stored with them are reported in `Diagnostics` as `EMAIL_STORE_NSF_...`, and the item's
`ContentAvailability` shows that it is incomplete. See the [support
matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md) for what has been
verified. The inbox, one LZ1 attachment, contacts and groups were checked on databases made by Notes and Domino. No such
database with calendar entries, tasks or meeting mail was available, so compare some of them before a migration. Messages in several
folders, in folders of the user and in the sent, draft, junk and trash folders were checked only on generated
databases.

### Recovering damaged DBX and OLM files

`EmailStore.Salvage` recovers readable items from a DBX message database or an OLM archive that the normal
readers reject, for example after truncation, a broken index or a missing ZIP central directory. Each item is
written on its own, and a tab-separated manifest records whether it came back fully, partially or not at all,
with the source offset and the offset of the damage that stopped it. Rows whose `ItemId` starts with `source:`
follow the items and record source-level findings, such as a limit that stopped recovery or a damaged index; their
`Status` column holds the severity. The source is never modified and nothing is written outside the destination
folder. Temporary files that hold recovered content while it is written can be opened only by the current user.

```csharp
using OfficeIMO.Email.Store;

EmailStoreSalvageReport report = EmailStore.Salvage("Inbox.dbx", "Recovered");
foreach (EmailStoreSalvageEntry entry in report.Entries) {
    Console.WriteLine($"{entry.ItemId} {entry.Status} {entry.DamageCode}");
}

EmailStoreSalvageReport archive = EmailStore.Salvage("Outlook.olm", "Recovered OLM");
Console.WriteLine($"{archive.RecoveredCount} recovered, {archive.PartialCount} in part, {archive.NotRecoveredCount} not");
```

DBX recovery scans for message records and fragments instead of trusting the active index, so it still finds
messages when the index or header is damaged. A broken fragment chain yields the readable prefix as a partial
EML, and a chain stops where a link reaches another message's fragments rather than splicing them in. A
message record's chain that already holds the size the record declares also stops before a fragment that begins
another message. Fragment
chains that no surviving record references, including closed loops, are rebuilt when they start with a message
header. Recovered DBX MIME bytes are written unchanged by default; when converting to MSG, OFT or TNEF, content the
MIME reader could not decode marks the item partial.

OLM recovery reads entries from the central directory, or from local entry headers when the directory is missing
or damaged, and checks each entry against its CRC-32. A damaged XML entry is skipped and reported; when it is
truncated or fails its checksum, its complete records are still recovered and marked partial because they cannot
be verified. XML is read under the same limits as a normal read, and a record that exceeds a per-item limit is
reported on its own while the other records are exported; every skipped record gets a manifest row. Repairing a
damaged entry drops namespace declarations that repeat the one of a parent element, so a record that is over
`MaxPropertiesPerItem` only because of them can be recovered, although a normal read refuses it. A later
copy of an entry that was already recovered is skipped before it is decoded. Searching for the data descriptors of
entries without recorded sizes has a bound proportional to the archive's length, so an archive with many such
entries reports `EMAIL_STORE_OLM_SALVAGE_SEARCH_LIMIT` instead of rescanning the file for each one. Recovery decodes at
most 256 MB plus 100 times the size of the file, or `MaxArchiveDecodedBytes` when that is less, and reports
`EMAIL_STORE_OLM_SALVAGE_DECODED_LIMIT` for what it leaves out. A message whose
attachment entry is damaged is recovered without that attachment and marked partial.
OLM items are written as MSG by default. Conversion loss is reported in each item's diagnostics rather than
rejecting the item. To reject lossy items instead, pass
`new EmailStoreSalvageOptions { LossPolicy = OfficeLossPolicy.Fail }`.

### Apple Mail and Outlook for Mac

Open an exported Apple Mail `.mbox` package, its containing folder, or a copied Mail directory
with `EmailStore.Open(path)`. Packages containing an aggregate `mbox` file and directories
containing individual EMLX messages use the same folder and item APIs. Account directories remain
part of folder identity, empty mailbox folders are retained, and AppleDouble `._` sidecars are skipped.
`MaxDirectoryEntries` bounds every visited entry, including unrelated files and directories;
message/attachment-storage file, item, folder, depth, and source-byte limits are separate.

EMLX reads support XML and binary property lists. `document.Properties["Emlx:Metadata"]` contains
an ordinal, case-sensitive metadata dictionary. This is the authoritative editable catalog; flat
`Emlx:Metadata:*` properties are read aliases and are used for writing only when no catalog exists. Editing and
writing EMLX preserves unknown supported values and unknown flag bits while updating projected
message flags. Unsupported or malformed trailers remain in `Emlx:RawMetadata`: `Fail` rejects
opaque metadata rewrites, while `Report` copies the trailer unchanged and reports that edits
could not be reconciled. The default `Fail` policy rejects exports that omit retained EMLX, OLM
or MAPI/TNEF metadata, including regenerated embedded messages. Regenerated embedded messages also
undergo the same calendar, contact and protected-content loss checks as the outer message, including
task payloads synthesized from `TaskCommunication.EmbeddedTask`.
Exact preserved MIME attachment payloads are copied without regenerating their projected models.
Select `new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }` to export
the common message content with diagnostics for the omitted fields.

Live EMLX, mbox and OLM sessions validate their source with a bounded SHA-256 before and after each
selected read, rejecting detected changes including same-length edits. Directory sessions pin each message and recovered attachment
file when it is first projected, and reject subsequent content changes. A detected change expires
retained attachment streams; reopen the session to read the changed source.
The buffer size stays fixed, but each check reads the complete artifact or selected directory file.
Use `EmailStore.OpenSnapshot` for repeated reads of a standalone archive when a private stable
copy can avoid repeated source hashing. The initial snapshot copy and hash perform source I/O.
Use an exported or otherwise quiescent archive when the source is actively written; these reads do
not take an atomic filesystem snapshot.
Directory sessions recover empty MIME parts in `Messages/<numeric-id>.partial.emlx`
from `Attachments/<numeric-id>/<one-based-MIME-part-path>/<file>`. For example, nested part
`2.1` is the first child of the second root part. Each part directory must contain exactly
one nonempty regular file. Recovery uses MIME identity rather than the attachment filename and
never leaves the selected root or follows links. Opening just `Messages` or a standalone
EMLX file cannot grant access to sibling storage.

`Emlx:RecoveredPartCount` and `Emlx:UnresolvedPartCount` describe the identified placeholders.
Base64, quoted-printable, 7bit, 8bit and binary placeholders are reconstructed as Base64;
original transfer formatting and payload-dependent integrity headers are not retained.
Missing, ambiguous, malformed, unsupported-encoding and protected parts remain unavailable.
Unresolved content is marked indeterminate in `ContentAvailability` and reported during
conversion. Apple’s `X-Apple-Content-Length` is retained as provenance; it is not a verified
decoded sibling length. Metadata reads also use a bounded temporary reconstruction to
derive actual payload lengths. Selected streaming reads return session-owned content sources.
Offline recovery cannot establish whether further content exists remotely, so partial
sources retain a completeness diagnostic; `Fail` rejects the conversion, while `Report`
accepts it with that diagnostic. The [qualification runner](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/Email/README.md)
distinguishes the pinned independent storage fixture from native Apple Mail acceptance.

OLM sessions retain summaries and the recently read records of one XML entry. An entry is read record by record, and a
record with more fields than `MaxPropertiesPerItem` is refused while it is read. They
preserve nested, repeated, attributed, and case-colliding fields as XML fragments in
`Olm:StructuredProperties`, and item attributes in `Olm:ItemAttributes`. Export reports archive
metadata that has no target representation. OLM creation and rewriting are outside the contract.

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("Mail Export");
EmailStoreItemReference reference = session.EnumerateItems().First();
EmailStoreItem selected = session.ReadItem(reference,
    new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true });
```

EMLX, Mbox, mailbox-directory, and OLM selected reads honor the streaming preference. Decoded attachment
files belong to the session; disposing it closes outstanding readers and expires their content
sources. Repeated streaming reads consume the session's aggregate attachment and retained-read
budgets. Keep the session open while writing or copying that content.

### Store-backed attachment content

`EmailAttachment.Content` remains the simple in-memory representation. A mailbox or archive provider can instead set
`ContentSource` to an `IEmailContentSource` that opens a fresh decoded stream on demand:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStoreItemReference reference = session.EnumerateItems().First();
EmailDocument message = session.ReadItem(reference).Document;

foreach (EmailAttachment attachment in message.Attachments) {
    using Stream content = await attachment.OpenContentStreamAsync();
    Console.WriteLine($"{attachment.FileName} starts with byte {content.ReadByte()}");
}
```

EML, MSG, and TNEF writers consume either representation through the same bounded path. The interface deliberately
contains no PST, OST, MAPI, or Outlook types, so mailbox and store owners can yield ordinary `EmailDocument`
instances while keeping source lifetime and property-stream access in the owning Store API area.

## Safe HTML and text projection

Install the optional `OfficeIMO.Email.Html` bridge when a consumer needs one shared body-selection, RTF-fallback,
sanitization, and resource-resolution contract. It chooses HTML, RTF, or plain text under an explicit policy, blocks
remote resources by default, resolves CID/content-location/filename references, and exposes bounded operation-scoped
resources plus a prepared `HtmlConversionDocument`. `OfficeIMO.Email.Pdf` and `OfficeIMO.Reader.Email` consume this
same bridge; Reader can then project the prepared safe document to text or Markdown. The core `OfficeIMO.Email` package
does not reference AngleSharp or another HTML engine.

## Inspect local email data

`EmailDataArtifact.Inspect` in `OfficeIMO.Email.Data` reports metadata through the existing artifact readers:

```csharp
using OfficeIMO.Email.Data;

using EmailDataArtifact file = EmailDataArtifact.Open("message.eml", EmailDataOpenOptions.CreateForInspection());
EmailDataInspectionReport report = file.Inspect(new EmailDataInspectionOptions { MaxSamples = 32 });
foreach (EmailDataBodyAlternative body in report.Bodies)
    Console.WriteLine($"{body.Kind}: {body.CharacterCount} UTF-16 units; charset {body.DeclaredCharset}");
```

Individual-message reports include body alternatives, declared charsets, attachment metadata, protected-wrapper
classification, transport-signature header names and bounded diagnostic code/severity samples. They omit body
text, signature values, linked paths and original diagnostic messages, and never open deferred attachment streams.
Signature presence does not establish authenticity: `CryptographicallyVerified` is false.

Store and OAB inspection reports catalogs and declared counts without projecting all messages or address-book
entries. ICS/VCF inspection reports parsed root counts; use those format owners' `Validate()` operations for
semantic validation. These reports do not promise completeness beyond the selected owner's catalog or read policy.

`EmailDataOpenOptions.CreateForInspection` bounds individual messages and decoded properties to 16 MiB, store files to
4 GiB and 10,000 items, and OAB components to 64 MiB. Change the returned options for
other limits, or inspect a file that is already open with your own.
Sample truncation and a bounded signature-header scan are visible in the report. Install `OfficeIMO.Email.Html`
for the optional HTML safety adapter. Inspection does not access the network, discover certificates, decrypt,
verify signatures, follow linked attachments or change the source.

## Resource limits

Email reads expose an aggregate `ProcessingBudget` snapshot. MIME, MSG, embedded TNEF, and streaming payload paths share one operation ledger, so nested parsers do not receive fresh attachment, property, or structural allowances. A limit failure is an `OfficeLimitExceededException` that names the limit and holds no message content.

`EmailLoadOptions` applies its limits before retaining decoded content. It controls source size, header size and count, MIME part count and depth, per-attachment and aggregate attachment bytes, embedded-message depth, CFB directory entries, MAPI properties and decoded property bytes, and TNEF attributes.

Use `IncludeAttachmentContent = false` when only attachment metadata is needed. Parsing still validates the source
structure, but ordinary decoded attachment payloads are not retained in the result model. Calendar and vCard parts
that define the typed item are retained because they are semantic message content, not optional file payloads.

## Reader integration

`OfficeIMO.Reader.Email` recognizes `.eml`, `.msg`, `.oft`, `.mbox`, `.mbx`, `.tnef`, `winmail.dat`, `.ics`, `.vcs`,
`.vcf`, `.vcard`, PST, OST, OLM, EMLX, mailbox directories, and OAB data. Calendar and contact files route through the
public `IcsDocument` and `VCardDocument` engines. Store and address-book projections live in that same adapter package;
they add no separate NuGet layer and reuse this package's parsers and models. Rich results include envelope and Outlook
metadata, structured diagnostics, materializable attachment assets, embedded messages, and chunks extracted through
the Reader handlers configured by the host.

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddEmailHandlers()
    .Build();
OfficeDocumentReadResult result = reader.ReadDocument("message.msg");

Console.WriteLine(result.Source.Title);
foreach (OfficeDocumentAsset attachment in result.Assets) {
    Console.WriteLine($"{attachment.FileName}: {attachment.Length}");
}
```

## Scope boundary

`OfficeIMO.Email` owns offline artifact parsing, serialization, and format-neutral Outlook data. It does not connect to mail servers, authenticate users, send messages, or discover certificates or private keys. `EmailDocument.Security` holds `Sign`, `Encrypt`, `SignAndEncrypt`, `Verify`, `Decrypt` and `DecryptAndVerify`, which are thin data-oriented adapters over a caller-supplied `IOfficeSecurityProvider`: Email owns bounded MIME construction and exact protected-byte handling, while the provider owns CMS, certificates, and trust policy. The adapters create signed or encrypted MIME, verify exact clear-signed bytes and opaque signed-data, decrypt caller-selected EnvelopedData recipients, retain the original protected artifact, and return a separate parsed protected-content document when possible. Certificate/key and provider selection remain explicit and caller-owned.

The package does not expose general-purpose CFB transactions. Its Store API area owns PST, OST, OLM, EMLX, Mbox,
Apple Mail, and Maildir traversal, selection, validation, native export, verified conversion, multi-store merge, and
verified atomic rewrite mutation of an existing Unicode PST. ANSI PST mutation, OST mutation/writing,
in-place NDB editing, append, in-place repair, and password/encryption authoring remain outside the contract. Store
also owns distinct-destination verified compaction and query/size-based split; neither operation edits the open source.

For exact pass-through of an ordinary unprotected artifact, read with `PreserveRawSource = true` and write with
`PreserveRawSource = true`. Protected artifacts use safe unchanged pass-through automatically.

## Dependency footprint

- **External:** no third-party email engine or Outlook interop. `System.Text.Encoding.CodePages` supplies legacy encodings.
- **OfficeIMO:** `OfficeIMO.Core` and `OfficeIMO.Rtf`. MIME, MSG/MAPI, TNEF, mbox, iCalendar, vCard, Store, OAB, protected-wrapper detection, and compressed-RTF handling remain first-party and ship in this package.
- **Optional security:** install `OfficeIMO.Security` for S/MIME CMS/X.509 signing, encryption, verification, and decryption, or provide another `IOfficeSecurityProvider`. It is not a transitive Email dependency.
- **Optional HTML:** install `OfficeIMO.Email.Html` for safe body/resource projection. HTML and RTF-to-HTML dependencies remain outside this core package.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 8 | 0 | 0 | 0 | 8 | 0 |
| Read | 16 | 0 | 0 | 0 | 0 | 0 |
| Edit | 6 | 0 | 4 | 1 | 5 | 0 |
| Preserve | 2 | 4 | 0 | 0 | 5 | 0 |
| Inspect | 16 | 0 | 0 | 0 | 0 | 0 |
| Validate | 12 | 0 | 0 | 0 | 0 | 3 |
| Remove | 0 | 0 | 0 | 0 | 1 | 4 |
| Convert | 12 | 0 | 0 | 0 | 0 | 0 |
| Export | 7 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Email` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
