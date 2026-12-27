---
title: "OfficeIMO.Email vs MimeKit, MsgReader, XstReader"
description: "Compare OfficeIMO.Email with MimeKit, MsgReader and XstReader by format, signatures and missing features, and map the calls you already use to working code."
meta.eyebrow: ".NET email library comparison"
meta.outcome: "Choose an email library by the files and signatures you need, then move call by call"
meta.primary_label: "Read the email guide"
meta.primary_url: "/docs/email/"
---

MimeKit reads and writes Internet mail (EML and MIME). MsgReader reads Outlook MSG files. XstReader reads Outlook PST and OST mailboxes. OfficeIMO.Email covers all of these files with one message type, and also writes MSG and new PST files. It doesn't connect to a mail server, and it doesn't create OpenPGP or DKIM signatures.

The facts here were checked on 27 December 2026 against MimeKit 5.2.0, MsgReader 6.2.3 and the current source of XstReader.Api. The sources are the [MimeKit repository](https://github.com/jstedfast/MimeKit) and [documentation](https://mimekit.net/docs/html/Introduction.htm), the [MsgReader repository](https://github.com/Sicos1977/MSGReader) and the [XstReader.Api guide](https://github.com/iluvadev/XstReader/blob/master/XstReader.Api.md). MimeKit, MsgReader and OfficeIMO use the MIT license, and XstReader uses MS-PL.

## Choose MimeKit when

- you send or receive mail. MailKit builds on MimeKit for SMTP, IMAP and POP3, and OfficeIMO doesn't replace it;
- you sign or encrypt with OpenPGP, or add DKIM or ARC signatures;
- you need the exact MIME tree: every part, its headers and its order, also after an edit;
- the job is only EML, and MimeKit already does it well.

## Choose MsgReader when

- you only read MSG or EML files, and the current code works;
- you want its ready-made export of a message to a folder with `Reader.ExtractToFolder`, also from COM.

## Choose XstReader when

- you only read messages and attachments from PST or OST files, and want a small library with just that job. Its last code change was in April 2023.

## Choose OfficeIMO.Email when

- the same code has to handle EML, MSG, OFT, `winmail.dat`, PST, OST, OLM, NSF, mbox, DBX, EMLX and Maildir;
- you convert between these formats and need to know what was lost;
- you write MSG files, or create PST files;
- you read appointments, contacts, tasks and calendars as well as messages;
- files come from outside, and sizes and nesting need limits.

## Compare the formats and features

OfficeIMO's details are in its [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md). It starts with the [known gaps](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-support-matrix.md#known-gaps).

| Task | OfficeIMO.Email | MimeKit | MsgReader | XstReader.Api |
| --- | --- | --- | --- | --- |
| EML and MIME | Read, write | Read, write | Read | No |
| Outlook MSG | Read, write | No | Read, remove attachments | No |
| `winmail.dat` (TNEF) | Read, write | Read, plus a low-level writer | Read | No |
| PST and OST | Read both, create new PST files | No | No | Read |
| mbox | Read, write | Read | No | No |
| S/MIME | Sign, encrypt, verify, decrypt | Sign, encrypt, verify, decrypt | Reads signed messages | No |
| OpenPGP | Verify, decrypt | Sign, encrypt, verify, decrypt | No | No |
| DKIM and ARC | Verify, with keys you look up | Sign, verify | No | No |
| SMTP, IMAP, POP3 | No | With MailKit | No | No |

## Move from MimeKit

| Task | MimeKit | OfficeIMO.Email |
| --- | --- | --- |
| Open a message | `MimeMessage.Load(path)` | `EmailDocument.Load(path)` |
| Sender | `message.From.Mailboxes` | `message.From` (one address) |
| Recipients | `message.To.Mailboxes`, `message.Cc.Mailboxes` | `message.Recipients`, each with `Kind` and `Address` |
| Address and name | `mailbox.Address`, `mailbox.Name` | `address.Address`, `address.DisplayName` |
| Parse an address | `MailboxAddress.Parse(text)` | `EmailAddress.Parse(text)` |
| Text and HTML | `message.TextBody`, `message.HtmlBody` | `message.Body.Text`, `message.Body.Html` |
| Attachments | `message.Attachments`, `part.FileName` | `message.Attachments`, `attachment.FileName` |
| Attachment content | `part.Content.DecodeTo(stream)` | `attachment.OpenContentStream()` or `attachment.Content` |
| Attached message | `MessagePart.Message` | `attachment.EmbeddedDocument` |
| Header | `message.Headers["X-Test"]` | `message.Headers`, found by `Name` |
| Create a message | `new MimeMessage()`, `BodyBuilder` | `EmailDocument.Create()`, then `Body` |
| Add an attachment | `builder.Attachments.Add(path)` | `message.AddAttachment(path)` |
| Picture in the HTML | `builder.LinkedResources.Add(path)` | `AddAttachment` with `IsInline` and `ContentId` |
| Save | `message.WriteTo(path)` | `message.Save(path)` |
| Read an mbox file | `new MimeParser(stream, MimeFormat.Mbox)` | `EmailMailbox.ReadMessages(path)` |
| `winmail.dat` | `tnefPart.LoadTnefMessage(options)`, `ConvertToMime` | `EmailDocument.Load("winmail.dat")` |

## Move from MsgReader

| Task | MsgReader | OfficeIMO.Email |
| --- | --- | --- |
| Open an MSG file | `new Storage.Message(path)` | `EmailDocument.Load(path)` |
| Open an EML file | `Mime.Message.Load(fileInfo)` | `EmailDocument.Load(path)` |
| Sender | `msg.Sender.Email`, `msg.Sender.DisplayName` | `message.From?.Address`, `message.From?.DisplayName` |
| Recipients | `msg.Recipients`, or `GetEmailRecipients` for text | `message.Recipients` |
| Dates | `msg.SentOn`, `msg.ReceivedOn` | `message.Date`, `message.ReceivedDate` |
| Bodies | `msg.BodyText`, `msg.BodyHtml`, `msg.BodyRtf` | `message.Body.Text`, `.Html`, `.Rtf` |
| Attachments | `msg.Attachments`, a list of `object` to cast | `message.Attachments`, all `EmailAttachment` |
| Attached message | An item of type `Storage.Message` | `attachment.EmbeddedDocument` |
| Remove an attachment | `msg.DeleteAttachment(item)`, `msg.Save(path)` | `message.RemoveAttachment(item)`, `message.Save(path)` |
| Appointment, contact, task | `msg.Appointment`, `msg.Contact`, `msg.Task` | `message.Appointment`, `message.Contact`, `message.Task` |

## Move from XstReader

| Task | XstReader.Api | OfficeIMO.Email |
| --- | --- | --- |
| Open a mailbox | `new XstFile(path)` | `EmailStore.Open(path)` |
| Folders | `file.RootFolder.Folders`, a tree | `store.Folders`, a flat list with `ParentId` |
| Messages | `folder.Messages` | `store.EnumerateItems()`, or one folder with `EmailStoreScope` |
| Subject and sender | `message.Subject`, `message.From` | `store.ReadSummary(item)` |
| Whole message | `message.Body`, `message.Attachments` | `store.ReadItem(item).Document` |
| Save an attachment | `attachment.SaveToFile(path)` | `attachment.OpenContentStream()` or `document.ExtractAttachments(folder)` |

## The same tasks in OfficeIMO

Install `OfficeIMO.Email`. The plain text of an HTML message needs `OfficeIMO.Email.Html` too.

```shell
dotnet add package OfficeIMO.Email
dotnet add package OfficeIMO.Email.Html
```

### Read a message

The same code opens EML, MSG, OFT and `winmail.dat`.

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
Console.WriteLine($"{message.Subject}, from {message.From?.Address}");

foreach (EmailRecipient recipient in message.Recipients.Where(item => item.Kind == EmailRecipientKind.To)) {
    Console.WriteLine($"To: {recipient.Address.DisplayName} {recipient.Address.Address}");
}

Console.WriteLine(message.ToPlainText());
```

### Save the attachments

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
EmailAttachmentExtractionResult result = message.ExtractAttachments("attachments",
    new EmailAttachmentExtractionOptions { UseOriginalNames = true, IncludeInline = false });
foreach (EmailAttachmentExtractionEntry entry in result.Entries) {
    Console.WriteLine(entry.OutputPath ?? $"{entry.OriginalName} not saved: {entry.Diagnostics[0].Message}");
}
```

Existing files are never replaced. A name that is taken gets a number, and characters that a file name can't have become underscores. An attached message is saved as EML. To read the content yourself, use `attachment.OpenContentStream()`.

### Create a message and save it as EML and MSG

```csharp
using OfficeIMO;
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Create();
message.From = new EmailAddress("ann@example.com", "Ann");
message.AddRecipient(EmailRecipientKind.To, new EmailAddress("ben@example.com", "Ben"));
message.Subject = "Quarterly report";
message.Date = DateTimeOffset.Now;
message.MessageId = $"<{Guid.NewGuid():N}@example.com>";
message.Body.Text = "The report is attached.";
message.Body.Html = "<p>The report is attached.</p><img src=\"cid:logo\">";
message.AddAttachment("report.pdf");
message.AddAttachment("logo.png", new EmailAttachmentOptions { IsInline = true, ContentId = "logo" });

var options = new EmailSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail };
message.Save("report.eml", options);
message.Save("report.msg", options);
```

`Fail` refuses to replace an existing file. The default is to replace it.

### Save received mail again

Most received mail has a DKIM signature, and writing the message again breaks it. `Save` removes a DKIM, DomainKeys or ARC signature that no longer matches and reports a warning.

```csharp
using OfficeIMO;
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("received.eml");
message.Subject = "Reviewed: " + message.Subject;

EmailSaveReport report = message.Save("reviewed.eml",
    new EmailSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail });
foreach (EmailDiagnostic diagnostic in report.NativeDiagnostics) {
    Console.WriteLine($"{diagnostic.Severity}: {diagnostic.Message}");
}
```

Set `LossPolicy` to `OfficeLossPolicy.Fail` to refuse instead, or choose with `SignatureMutationPolicy`. To keep the signature of a message you didn't change, copy the file. Messages with an S/MIME or OpenPGP signature are not changed silently: an edit that would break one is refused.

### Read a PST or OST file

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore store = EmailStore.Open("archive.pst");
foreach (EmailStoreFolderInfo folder in store.Folders) {
    Console.WriteLine($"{folder.Name}: {folder.ItemCount}");
}

foreach (EmailStoreItemReference item in store.EnumerateItems()) {
    EmailStoreItemSummary summary = store.ReadSummary(item);
    Console.WriteLine($"{summary.ReceivedAt ?? summary.SentAt}: {summary.Subject}");
    using EmailDocument document = store.ReadItem(item).Document;
    Console.WriteLine($"{document.Attachments.Count} attachments");
}
```

### Read an mbox file and turn it into a PST

```csharp
using OfficeIMO;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

foreach (var result in EmailMailbox.ReadMessages("inbox.mbox")) {
    Console.WriteLine(result.Entry.Document.Subject);
}

using EmailStore store = EmailStore.Open("inbox.mbox");
EmailStorePstExportReport report = store.SaveAsPst("inbox.pst",
    new EmailStorePstExportOptions { FileConflict = OfficeFileConflictPolicy.Fail });
Console.WriteLine($"{report.ItemsWritten} messages written");
```

Without `FileConflict`, `SaveAsPst` replaces a file that is already there.

### Send with MailKit

Build or convert the message here, then hand it to MimeKit. Include Bcc, because MailKit takes the recipients from the message and leaves the Bcc header out when it sends.

<!-- docs-check: skip -->
```csharp
byte[] eml = message.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, IncludeBccHeader = true });
MimeMessage mime = MimeMessage.Load(new MemoryStream(eml));
smtpClient.Send(mime);
```

## Check when you switch

- **`Save` can refuse.** If the target format cannot hold something, `Save` throws `OfficeConversionException` and names what would be lost. Set `LossPolicy` to `OfficeLossPolicy.Report` to save anyway and read the report.
- **Bcc is left out when an EML file is written new.** MimeKit's `WriteTo` writes it. Set `IncludeBccHeader` to do the same. A copy kept with `PreserveRawSource` has the original bytes, including a Bcc header if there was one.
- **`Date` and `Message-ID` are yours to set.** `new MimeMessage()` fills in both, and `EmailDocument.Create()` doesn't.
- **An edit rebuilds the MIME parts.** Text, attachments and most headers stay, but nested multiparts and headers on single parts can change. MimeKit keeps the tree.
- **`Attachments` includes inline pictures.** Filter with `IsInline`. In MimeKit those are in `BodyParts`.
- **Extra text parts are attachments.** When a message has several text parts, the first is `Body.Text` and the others can appear in `Attachments`, also without a file name.
- **Limits are on.** The defaults are 256 MiB per message and 128 MiB per attachment. `EmailLoadOptions` changes them.
- **Unusual addresses are kept.** An address without a domain, or with two dots in a row, stays in the list where MimeKit can drop it. The [parser comparison](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.email-parser-comparison.md) lists more differences with examples.
- **A folder of MSG files is not a mailbox.** `EmailStore.Open` reads the EML files in a folder and reports the MSG files it left out. Open each one with `EmailDocument.Load`.
- **Reading only the subject costs more.** OfficeIMO reads the whole message, so listing many loose files can take longer than with a reader that stops at the headers. In a PST or OST file, use `ReadSummary`.

Continue with [messages and conversion](/docs/email/messages-and-conversion/), [mailbox stores](/docs/email/mailbox-stores/), and [email safety and verification](/docs/email/safety-and-verification/).
