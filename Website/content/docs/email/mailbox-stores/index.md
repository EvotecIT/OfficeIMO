---
title: "Read and Convert PST, OST, and Mailbox Stores"
description: "Open PST, OST, OLM, mbox, EMLX, Apple Mail, and Maildir stores, export their messages, and convert a store to a new PST with verification."
meta.seo_title: "Read PST, OST, OLM, and export stores to PST in .NET"
order: 38
packages:
  - OfficeIMO.Email
cmdlets:
  - Open-OfficeEmailMailbox
  - Save-OfficeEmailMailbox
  - New-OfficeEmailMailboxLoadOptions
commands:
  - officeimo agent search-email
limits: "Store conversion always writes a new PST; it never rewrites the source PST or OST in place."
search_terms:
  - read pst
  - ost to pst
  - olm to pst
  - mbox
  - extract emails from pst
verified: 2026-11-14
---

`EmailStore` (namespace `OfficeIMO.Email.Store`) opens PST, OST, Outlook for Mac OLM, Zimbra TGZ exports, Notes and Domino NSF, mbox, EMLX, Apple Mail, Maildir, and mailbox directories without Outlook. Items come back as ordinary `EmailDocument` objects, with folder, store metadata, and diagnostics alongside. Set `EmailStoreReaderOptions` limits before opening large or untrusted stores.

## List folders and messages in a PST or OST

### C#

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");

Dictionary<EmailStoreFolderId, string> folderNames = session.Folders.ToDictionary(folder => folder.Id, folder => folder.Name);
foreach (EmailStoreFolderInfo folder in session.Folders) {
    Console.WriteLine($"{folder.Name}: {folder.ItemCount} items");
}

foreach (EmailStoreItemReference reference in session.EnumerateItems().Take(1000)) {
    EmailStoreItem item = session.ReadItem(reference);
    Console.WriteLine($"{folderNames[item.FolderId]}: {item.Document.Subject}");
}
```

### CLI

Search a mailbox and print bounded results:

```sh
officeimo agent search-email archive.pst --query invoice --take 10
```

## Export every message as EML

### C#

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStoreExportReport report = session.SaveAsMessages("messages");

Console.WriteLine($"{report.SucceededCount} messages exported, {report.FailedCount} failed");
foreach (EmailStoreExportEntry entry in report.Entries.Where(entry => !entry.Succeeded)) {
    Console.WriteLine($"{entry.Reference.Id.Value}: {string.Join(" ", entry.Diagnostics.Select(diagnostic => diagnostic.Message))}");
}
```

The export makes a folder for each mailbox folder and names each file after its subject and item identifier. One damaged
message doesn't stop the rest. Set `EmailStoreExportOptions.Format` to write MSG instead of EML.

## Read an mbox file

`EmailMailbox` loads a whole mbox file into memory and can save it again. For very large files, open it with `EmailStore` as shown above.

### C#

```csharp
using OfficeIMO.Email;

EmailMailbox mailbox = EmailMailbox.Load("archive.mbox");

foreach (EmailMailboxEntry entry in mailbox.Messages) {
    Console.WriteLine($"{entry.Document.Date:u} {entry.Document.Subject}");
}
```

### PowerShell

```powershell
$options = New-OfficeEmailMailboxLoadOptions -MaxMessageCount 5000
$mailbox = Open-OfficeEmailMailbox -Path .\archive.mbox -LoadOptions $options
$mailbox.Messages | ForEach-Object { $_.Document.Subject }
$mailbox | Save-OfficeEmailMailbox -Path .\copy.mbox
```

## Read an HCL Notes or Domino database

A local Notes mail database or address book opens without Notes. Search it, export its messages, or convert it with its calendar, tasks and contacts to PST like any other store.

### C#

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("jdoe.nsf");
EmailStoreExportReport report = session.SaveAsMessages("Exported EML");

Console.WriteLine($"{report.SucceededCount} messages exported, {report.FailedCount} failed");
foreach (EmailStoreExportEntry entry in report.Entries.Where(entry => !entry.Succeeded)) {
    Console.WriteLine($"{entry.Reference.Id.Value}: {string.Join(" ", entry.Diagnostics.Select(diagnostic => diagnostic.Message))}");
}
foreach (EmailDiagnostic diagnostic in session.Diagnostics) {
    Console.WriteLine($"{diagnostic.Location ?? "database"}: {diagnostic.Message}");
}
```

The reader supports file versions 43 and 52, the defaults of release 9 and of releases 10 to 14.5. It also reads the optional versions 53 and 55, which were checked only on application databases. Messages come back in their Notes folders. A message that is in several folders is listed once, and `Document.Properties["Nsf:Folders"]` has all of them. Calendar entries, tasks, contacts and groups are items of their own kind in folders for them, with repeats, changed occurrences, attendees and alarms. Encrypted databases are refused, and attachments or messages that cannot be read are listed in the diagnostics. Internet mail and its attachments were checked against public databases with file version 43. Notes rich-text mail and mail with file version 52 were only tested with generated databases so far, so compare a few messages before a large migration. Contacts and groups were checked on a public address book. Calendar entries, tasks and meeting mail were only tested with generated databases.

## Convert an OST, OLM, or mbox store to PST

`SaveAsPst` writes a new PST and, by default, verifies it against the source after writing. A conversion that would lose content stops and leaves the destination unchanged; the examples set `LossPolicy` to `Report`, which skips what cannot be read and lists every loss in the report.

### C#

```csharp
using OfficeIMO;
using OfficeIMO.Email.Store;

using EmailStore source = EmailStore.Open("mailbox.ost");

EmailStorePstExportReport report = source.SaveAsPst(
    "mailbox-export.pst",
    new EmailStorePstExportOptions {
        LossPolicy = OfficeLossPolicy.Report,
        Scope = { IncludeAssociatedItems = true, IncludeOrphanedItems = true }
    });

Console.WriteLine($"Converted: {report.ConvertedItems}");
Console.WriteLine($"Skipped: {report.SkippedItems}");
Console.WriteLine($"Verified: {report.Verification?.IsSuccessful}");
```

With explicit input limits:

```csharp
using OfficeIMO;
using OfficeIMO.Email.Store;

var readerOptions = new EmailStoreReaderOptions {
    MaxItems = 100_000,
    MaxAttachmentBytes = 64L * 1024 * 1024,
    MaxTotalAttachmentBytes = 2L * 1024 * 1024 * 1024
};

using EmailStore source = EmailStore.Open("archive.olm", readerOptions);
EmailStorePstExportReport report = source.SaveAsPst(
    "archive.pst",
    new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });

Console.WriteLine($"{report.ConvertedItems} converted, {report.SkippedItems} skipped");
```

## Read or create a Zimbra TGZ archive

Zimbra exports a mailbox as a `.tgz` file. Open it like any other store: folders, messages, contacts, calendars and tasks come back with their flags, tags and dates. `SaveAsZimbraArchive` creates an archive for Zimbra's import from any store.

### C#

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("ann@example.com.tgz");
Console.WriteLine($"{session.Folders.Count} folders, {session.EnumerateItems().Count()} items");

using EmailStore archive = EmailStore.Open("archive.pst");
EmailStoreFolderExportReport report = archive.SaveAsZimbraArchive("mailbox.tgz");

Console.WriteLine($"{report.SucceededCount} written, loss reported: {report.HasLoss}");
```

The created archive keeps folders, dates and the read state. Tags and other flags are listed in the report as a loss, because Zimbra's import does not read them from such an archive. Reading is tested with exports that Zimbra published from its own test servers. No created archive has been imported into a Zimbra server yet, so try the import with a test account first.

## Verify a migration without storing message content

Conversion can write a verification manifest of keyed fingerprints, match status, paths, and lengths. It holds no subjects, addresses, attachment names, or body text.

### C#

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

string encodedKey = Environment.GetEnvironmentVariable("OFFICEIMO_EMAIL_DIGEST_KEY")
    ?? throw new InvalidOperationException("Set OFFICEIMO_EMAIL_DIGEST_KEY to a Base64-encoded key of at least 16 bytes.");

var verificationOptions = new EmailSemanticComparisonOptions { DigestKey = Convert.FromBase64String(encodedKey) };

using EmailStore source = EmailStore.Open("source.ost");

EmailStorePstExportReport report = source.SaveAsPst(
    "destination.pst",
    new EmailStorePstExportOptions {
        VerificationOptions = verificationOptions,
        VerificationManifestPath = "destination.verification.tsv"
    });

if (report.Verification is { IsSuccessful: false } verification) {
    foreach (EmailStorePstVerificationIssue issue in verification.Issues) {
        Console.WriteLine($"{issue.SourceItemId}: {issue.Code}");
    }
}
```

Keep the digest key as a secret outside the application. The same key is needed to compare saved fingerprints later.
