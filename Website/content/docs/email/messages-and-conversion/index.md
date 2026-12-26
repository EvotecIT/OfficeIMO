---
title: "Read and Convert Email Messages"
description: "Read EML, MSG, OFT, and TNEF (winmail.dat) messages, convert between them, check for conversion loss, stream large attachments, and render a message to PDF."
meta.seo_title: "Convert EML, MSG, OFT, TNEF, and winmail.dat in .NET"
order: 37
packages:
  - OfficeIMO.Email
  - OfficeIMO.Email.Pdf
cmdlets:
  - Open-OfficeEmail
  - Save-OfficeEmail
  - New-OfficeEmailLoadOptions
  - New-OfficeEmailSaveOptions
  - Convert-OfficeDocument
commands:
  - officeimo convert
  - officeimo agent inspect-email
limits: "The .NET writer blocks known semantic loss by default. The MSG-to-EML CLI route reports omitted Outlook-specific metadata and accepts it unless --require-no-loss is set."
search_terms:
  - msg to eml
  - eml to msg
  - winmail.dat
  - read outlook msg
  - email to pdf
verified: 2026-11-14
---

`EmailDocument` is one model for EML/MIME, Outlook MSG and OFT, and TNEF payloads such as `winmail.dat`. It keeps recipients, bodies, attachments, inline resources, embedded messages, MAPI properties, and typed Outlook item fields. `OfficeIMO.Email.Pdf` adds PDF and image rendering of a message.

## Read a message

### C#

```csharp
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("message.msg");

Console.WriteLine(message.Subject);
Console.WriteLine(message.From?.Address);
Console.WriteLine(message.Date);
Console.WriteLine(message.Body.Text ?? message.Body.Html);

foreach (EmailRecipient recipient in message.Recipients) {
    Console.WriteLine($"{recipient.Kind}: {recipient.Address.Address}");
}

foreach (EmailAttachment attachment in message.Attachments) {
    Console.WriteLine($"{attachment.FileName} ({attachment.Length} bytes)");
}
```

### PowerShell

```powershell
$message = Open-OfficeEmail -Path .\message.msg
$message.Subject
$message.Attachments | Select-Object FileName, Length
```

### CLI

Print a bounded summary of a message:

```sh
officeimo agent inspect-email message.msg
```

`OfficeIMO.Email.Html` adds `message.ToPlainText()`, which returns text whether the message has a plain-text, HTML or RTF body.

When you don't know whether a file is a message, a mailbox, a calendar or a contact file, open it with `EmailDataArtifact.Open`:

```csharp
using OfficeIMO.Email.Data;

using EmailDataArtifact file = EmailDataArtifact.Open("unknown-file");
Console.WriteLine($"{file.Kind}: {file.Email?.Subject}");
```

## Save attachments

### C#

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.msg");
EmailAttachmentExtractionResult saved = message.ExtractAttachments("attachments",
    new EmailAttachmentExtractionOptions { UseOriginalNames = true });

foreach (EmailAttachmentExtractionEntry entry in saved.Entries) {
    Console.WriteLine(entry.OutputPath ?? $"{entry.OriginalName} not saved: {entry.Diagnostics[0].Message}");
}
```

Names come from the message and are made safe for the file system. An existing file is never overwritten: the next one
becomes `report (2).pdf`.

## Reply and forward

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
var me = new EmailAddress("ben@example.com", "Ben Example");

message.ReplyAll(me, "Thanks, I will read it today.").Document.Save("reply.eml");

EmailDocument forward = message.Forward(me, "For your records.",
    new EmailCompositionOptions { IncludeAttachments = true }).Document;
forward.AddRecipient(EmailRecipientKind.To, new EmailAddress("archive@example.com"));
forward.Save("forward.eml");
```

`Reply`, `ReplyAll` and `Forward` quote the plain text of the original. Above it, a reply says who wrote the original and when,
and a forward lists its From, Sent, To, Cc and Subject. A message with only HTML has no plain text, so the draft has no quotation
and `Diagnostics` of the result has `EMAIL_COMPOSITION_PLAIN_BODY_UNAVAILABLE`. For such messages use `ReplyAsHtml`,
`ReplyAllAsHtml` and `ForwardAsHtml` from `OfficeIMO.Email.Html`, which quote the HTML.

The subject keeps one "Re:" or "Fwd:". It replaces prefixes such as "AW: " or "Odp: ". Without the space, as in "AW:Topic", they
stay, because they can be part of the subject. For another language, change `Wording`:

```csharp
using OfficeIMO.Email;

using EmailDocument message = EmailDocument.Load("message.eml");
var me = new EmailAddress("ben@example.com", "Ben Example");

var options = new EmailCompositionOptions();
options.Wording.ReplyPrefix = "AW:";
options.Wording.Line = "Am {date} schrieb {sender}:";
options.Wording.LineWithoutDate = "{sender} schrieb:";
options.Wording.UnknownSender = "ein unbekannter Absender";
message.Reply(me, "Vielen Dank.", options).Document.Save("antwort.eml");
```

## Convert MSG to EML and back

`Save` picks EML, MSG, OFT, or TNEF from the destination extension. Set `EmailSaveOptions.Format` when the destination has another extension.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("message.msg");
var options = new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report };
EmailSaveReport converted = message.Save("message.eml", options);
foreach (EmailDiagnostic diagnostic in converted.NativeDiagnostics) {
    Console.WriteLine(diagnostic.Message);
}

EmailDocument fromEml = EmailDocument.Load("message.eml");
fromEml.Save("message.bin", new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });
```

The asynchronous methods use asynchronous file I/O and observe cancellation:

```csharp
using OfficeIMO.Email;

using var cancellation = new CancellationTokenSource(TimeSpan.FromMinutes(1));

EmailDocument message = await EmailDocument.LoadAsync("message.eml",
    cancellationToken: cancellation.Token);
await message.SaveAsync("message.msg", cancellationToken: cancellation.Token);
```

### PowerShell

```powershell
$options = New-OfficeEmailSaveOptions -AllowLoss
Open-OfficeEmail -Path .\message.msg |
    Save-OfficeEmail -Path .\message.eml -SaveOptions $options -ReportVariable report
$report.Diagnostics
Open-OfficeEmail -Path .\winmail.dat | Save-OfficeEmail -Path .\imported.msg
```

Review the [conversion diagnostics](#check-what-a-conversion-would-lose) before accepting the loss of Outlook metadata or other fields.

### CLI

```sh
officeimo convert message.msg message.eml
officeimo convert winmail.dat imported.msg
```

MSG to EML retains Bcc recipients stored in the original file and reports Outlook-specific metadata that EML cannot carry.
Use `--require-no-loss` to block that omission. Other reported fidelity losses block both commands and leave the destination unchanged.

## Check what a conversion would lose

Known semantic loss is blocked by default. `AnalyzeConversion` reports why a destination format cannot represent part of the source, without writing anything.

### C#

```csharp
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("meeting.msg");

var options = new EmailSaveOptions { Format = EmailFileFormat.Eml };
EmailConversionReport report = message.AnalyzeConversion(options);

foreach (EmailDiagnostic diagnostic in report.NativeDiagnostics) {
    Console.WriteLine($"{diagnostic.Severity}: {diagnostic.Code}: {diagnostic.Message}");
}

if (report.CanWrite) {
    message.Save("meeting.eml", options);
}
```

To write anyway after showing the user what is lost, set the loss policy explicitly.

```csharp
using OfficeIMO;
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("meeting.msg");

var options = new EmailSaveOptions { Format = EmailFileFormat.Eml, LossPolicy = OfficeLossPolicy.Report };
EmailSaveReport result = message.Save("meeting.eml", options);

foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

### PowerShell

```powershell
$options = New-OfficeEmailSaveOptions -AllowLoss
Open-OfficeEmail -Path .\meeting.msg | Save-OfficeEmail -Path .\meeting.eml -SaveOptions $options -ReportVariable report
```

## Stream large attachments

Read into temporary files when attachment content should not stay in memory. Dispose the message after use: its temporary files are removed with it.

### C#

```csharp
using OfficeIMO.Email;

var options = new EmailLoadOptions {
    MaxInputBytes = 64L * 1024 * 1024,
    MaxAttachmentBytes = 32L * 1024 * 1024,
    ContentStorage = EmailReadContentStorage.TemporaryFiles
};

using EmailDocument message = await EmailDocument.LoadAsync("large-message.msg", options);

Directory.CreateDirectory("attachments");
int index = 0;
foreach (EmailAttachment attachment in message.Attachments) {
    await using Stream content = await attachment.OpenContentStreamAsync();
    await using FileStream output = File.Create(Path.Combine("attachments", $"{index++:D3}.bin"));
    await content.CopyToAsync(output);
}
```

`ExtractAttachments` streams too, and gives the files safe names.

### PowerShell

```powershell
$options = New-OfficeEmailLoadOptions -MaxInputBytes 64MB -MaxAttachmentBytes 32MB
$message = Open-OfficeEmail -Path .\large-message.msg -LoadOptions $options -ReportVariable report
$report.Diagnostics | Format-Table Severity, Code, Message
```

## Read Outlook appointments and other items

MSG and TNEF can hold appointments, contacts, tasks, journals, sticky notes, meeting messages, and distribution lists. Common fields are projected onto typed models, and the rest stay in the MAPI property bag.

### C#

```csharp
using OfficeIMO.Email;

EmailDocument item = EmailDocument.Load("meeting.msg");

if (item.OutlookItemKind == OutlookItemKind.Appointment && item.Appointment is not null) {
    Console.WriteLine(item.Appointment.Start);
    Console.WriteLine(item.Appointment.End);
    Console.WriteLine(item.Appointment.Location);
}
```

## Render a message to PDF

The PDF has a header block (subject, sender, recipients, date), the selected body, inline images, and a list of file attachments. Remote resources are blocked by default.

### C#

```csharp
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("message.eml");

await using FileStream pdf = File.Create("message.pdf");
await message.SaveAsPdfAsync(pdf, new EmailPdfExportOptions {
    IncludeAttachmentList = true
});
```

### PowerShell

```powershell
Convert-OfficeDocument -Path .\message.eml -OutputPath .\message.pdf
```

### CLI

```sh
officeimo convert message.msg message.pdf
```
