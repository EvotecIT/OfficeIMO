---
title: "Read, Write, and Convert Email and Outlook Files"
description: "OfficeIMO.Email reads and writes EML, MSG, OFT, TNEF, PST, OST, OLM, mbox, calendar and contact files in .NET, with no Outlook installed."
meta.seo_title: "Read and convert email and Outlook files in .NET"
order: 36
packages:
  - OfficeIMO.Email
cmdlets:
  - Open-OfficeEmail
  - Save-OfficeEmail
commands:
  - officeimo convert
search_terms:
  - outlook msg
  - eml
  - pst
  - email parser
  - winmail.dat
verified: 2026-11-14
---

`OfficeIMO.Email` works with saved email and Outlook data without Outlook, COM, or third-party message parsers. Use `EmailDocument` for single messages (EML/MIME, MSG, OFT, TNEF), `EmailStoreSession` for mailbox stores, and `IcsDocument` or `VCardDocument` for calendars and contacts.

| You want to | Page |
|---|---|
| Read, reply to, forward or convert EML, MSG, OFT, TNEF, or `winmail.dat`, or save attachments | [Read and Convert Email Messages](/docs/email/messages-and-conversion/) |
| Read PST, OST, OLM, Zimbra TGZ, Notes NSF, mbox, EMLX, Apple Mail, or Maildir, or convert a store to PST | [Read and Convert PST, OST, and Mailbox Stores](/docs/email/mailbox-stores/) |
| Read or update ICS, vCalendar, vCard, or Outlook recurrence | [Read and Edit Calendars, Contacts, and Outlook Items](/docs/email/calendars-and-contacts/) |
| Limit untrusted input, read diagnostics, or verify a migration | [Read Untrusted Email Safely and Verify Conversions](/docs/email/safety-and-verification/) |

When you don't know which kind of file you have, `EmailDataArtifact.Open` finds out and opens it with the right class.

For text extraction across many formats rather than format-specific editing, use the [Reader](/docs/reader/).

## Convert one message

`Save` picks the output format from the extension. A conversion that would lose protected content, recurrence data, or another known semantic is blocked unless you accept the loss explicitly.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Email;

EmailDocument message = EmailDocument.Load("message.msg");
Console.WriteLine(message.Subject);
Console.WriteLine(message.Body.Text);
var options = new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report };
EmailSaveReport converted = message.Save("message.eml", options);
foreach (EmailDiagnostic diagnostic in converted.NativeDiagnostics) {
    Console.WriteLine(diagnostic.Message);
}
```

### PowerShell

```powershell
$options = New-OfficeEmailSaveOptions -AllowLoss
Open-OfficeEmail -Path .\message.msg |
    Save-OfficeEmail -Path .\message.eml -SaveOptions $options -ReportVariable report
$report.Diagnostics
```

Use the C# and PowerShell loss options after reviewing what EML cannot carry.

### CLI

```sh
officeimo convert message.msg message.eml
```

The CLI reports Outlook-specific metadata that EML cannot carry. Add `--require-no-loss` to leave the destination unchanged when that omission is detected.

## What the package covers

| Family | Formats and operations |
|---|---|
| Messages | EML/MIME, MSG, OFT, TNEF, attachments, embedded messages, inline resources, HTML, plain text, and RTF bodies |
| Outlook items | Messages, appointments, contacts, tasks, journals, sticky notes, meeting items, and distribution lists |
| Stores | mboxo, mboxrd, mboxcl, mboxcl2, PST, OST, OLM, Zimbra TGZ, Notes NSF, EMLX, Apple Mail, Maildir, and mailbox directories |
| Calendars and contacts | ICS, vCalendar, vCard 2.1/3.0/4.0, recurrence, time zones, and reminders |
| Address books | Outlook Offline Address Book discovery, v4 entry decoding, search, and offline identity resolution |
| Verification | Structured diagnostics, bounded I/O, conversion analysis, semantic fingerprints, and comparison reports |
