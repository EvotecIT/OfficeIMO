# OfficeIMO.Email.Store

`OfficeIMO.Email.Store` is the fully managed mailbox-store API area included in the `OfficeIMO.Email` package for PST, OST, OLM, Zimbra TGZ, EMLX, DBX, NSF, Mbox, Apple Mail,
and Maildir sources. Read sessions never modify their source. Selected items project into the common
`OfficeIMO.Email.EmailDocument` model, and applications can create, verify, resume, or merge a separate Unicode PST
or explicitly mutate an existing Unicode PST through a verified atomic-rewrite transaction without Outlook, native
libraries, or third-party parser packages.

## Install

```powershell
dotnet add package OfficeIMO.Email
```

## Read a store

`EmailStore.Open` reads the folder catalog and leaves the items in the file. Folder discovery and item enumeration do not materialize
every PST/OST item or attachment:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");

EmailStoreFolderInfo inbox = session.Folders.Single(folder => folder.Name == "Inbox");
foreach (EmailStoreItemReference reference in session.EnumerateItems(
    new EmailStoreScope { FolderId = inbox.Id }).Take(100)) {
    EmailStoreItem item = session.ReadItem(reference);
    Console.WriteLine(item.Document.Subject);
}
```

The session keeps a bounded B-tree page cache, streams NBT entries and large table row-matrix blocks,
and resolves individual NIDs and BIDs on demand. Sessions are not thread-safe. A caller-owned stream
is left open by default and its original position is restored when the session is disposed.

## Search a huge PST or OST

PST/OST search reads only a small summary-property allowlist until the application explicitly selects an item.
Both scanning and returned results are bounded:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("mailbox.ost");

EmailStoreSearchReport report = session.Search(new EmailStoreQuery {
    Scope = { FolderId = session.Folders.Single(folder => folder.Name == "Inbox").Id },
    SubjectContains = "quarterly report",
    Since = DateTimeOffset.UtcNow.AddYears(-1),
    MaxItemsScanned = 250_000,
    MaxResults = 100
});
foreach (EmailStoreSearchResult match in report.Results) {
    Console.WriteLine($"{match.Summary.ReceivedAt:u} {match.Summary.Subject}");

    EmailStoreItem item = session.ReadItem(match.Reference);
    // Body, recipients, and attachments are projected only here.
}
```

`Search` leaves out an item that cannot be read, counts it in `ItemsSkipped` and lists it in `Diagnostics`. Set
`ContinueOnError = false` to make it fail instead. Use `EnumerateMatches` to receive each match as it is found; it has no
report, so it always throws at an unreadable item, after the matches found before it:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
foreach (EmailStoreSearchResult match in session.EnumerateMatches(new EmailStoreQuery { SubjectContains = "quarterly report" })) {
    Console.WriteLine(match.Summary.Subject);
}
```

Opening and enumerating a PST/OST does not load the complete NBT, BBT, folder contents, message bodies, or
attachments. The default source limit is 1 TiB and can be changed explicitly. One selected item is still subject to per-item, property, and attachment limits; use
`RetainAttachmentContent = false` for metadata/text ingestion so projected items do not retain attachment payloads.

Add `Terms` to search in subjects, bodies, recipients and attachment names. The report then holds the matched fields and a
plain-text snippet for each match. Every search that stops at a limit has a checkpoint for the next batch:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
var query = new EmailStoreQuery {
    Terms = { "invoice", "contoso" },
    MatchMode = EmailSearchMatchMode.AllTerms,
    TextFields = EmailStoreTextFields.Bodies | EmailStoreTextFields.AttachmentNames,
    MaxItemsScanned = 5_000,
    MaxResults = 100,
    MaxDecodedPropertyBytes = 16L * 1024 * 1024,
    MaxSearchableCharactersPerItem = 500_000,
    Resumable = true
};
do {
    EmailStoreSearchReport batch = session.Search(query);
    foreach (EmailStoreSearchResult match in batch.Results) {
        Console.WriteLine($"{match.Summary.Subject}: {match.Snippet}");
    }
    query.ContinueFrom = batch.NextCheckpoint;
} while (query.ContinueFrom != null);
```

A checkpoint belongs to one source and one query. Resuming with a changed scope, filter, term or sort order throws, and so
does a checkpoint saved by a version before 4.1. The limits may change between batches. `NextCheckpoint.Value` is the
text to save; `EmailStoreSearchCheckpoint.Parse` reads it back in another process. Creating a checkpoint reads and hashes the
whole source to identify it, so a query has to ask for it with `Resumable`. Without it a page that ended at a limit has no
checkpoint: `IsComplete` is false and `Diagnostics` has `EMAIL_STORE_SEARCH_NOT_RESUMABLE`. `query.Terms(words)` adds a list of
terms, and `query.Validate()` checks a query before a store is opened.

## Filter, sort and page

`Filter` combines typed conditions with `&`, `|` and `!`, and `Sort` orders the results. Without `Sort`, results come in
store order:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
var query = new EmailStoreQuery {
    Scope = { FolderId = session.FolderCatalog.FindSpecialFolder(EmailStoreSpecialFolderKind.Inbox)!.Id },
    Filter = EmailStoreFields.Subject.Contains("invoice") &
             EmailStoreFields.HasAttachments.EqualTo(true),
    Sort = {
        new EmailStoreSort(EmailStoreFields.ReceivedAt, descending: true),
        new EmailStoreSort(EmailStoreFields.Subject)
    },
    MaxItemsScanned = 250_000,
    MaxResults = 100,
    Resumable = true
};

EmailStoreSearchReport page = session.Search(query);
while (page.NextCheckpoint != null) {
    query.ContinueFrom = page.NextCheckpoint;
    page = session.Search(query);
}
```

Items with equal sort values keep a fixed order, so pages do not repeat or miss one. A sorted search has to read the
summaries of the whole scope before it returns the first page and keeps only matching rows. From the second page to
the last, the session keeps those rows, so more pages do not scan the store again. Every page still checks that the source
is unchanged. For a directory or a stream of your own that means reading it completely, so use a file path or
`OpenSnapshot` to go through many pages of a large store. For a file, the pages in between compare its length and last
write time only. They cannot notice a change that keeps both; the last page compares the complete file and then throws.
Use `OpenSnapshot` for a store that another program can change.

`EnumerateItems` streams items in order and observes cancellation per item. Backend reads are synchronous; run the
loop on a worker when a caller must not block.

## Select item parts and stream attachments

`ReadItem` can load metadata, bodies, recipients, attachment metadata, attachment content, embedded items, or
extended MAPI properties independently. Attachment content can remain behind a reopenable, forward-only stream:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

var storeOptions = new EmailStoreReaderOptions { RetainAttachmentContent = false };
using EmailStore session = EmailStore.Open("mailbox.ost", storeOptions);

EmailStoreItemReference reference = session.EnumerateItems().First();
EmailStoreItem item = session.ReadItem(reference, new EmailStoreItemReadOptions {
    Parts = EmailStoreItemReadParts.Metadata |
            EmailStoreItemReadParts.Bodies |
            EmailStoreItemReadParts.AttachmentMetadata |
            EmailStoreItemReadParts.AttachmentContent,
    MaxDecodedPropertyBytes = 16L * 1024 * 1024,
    PreferStreamingAttachmentContent = true
});

foreach (EmailAttachment attachment in item.Document.Attachments) {
    using Stream content = attachment.OpenContentStream();
    // Copy or inspect the payload while the EmailStore remains open.
}
```

Opening a deferred attachment stream does not decode its payload. Bytes are pulled as the caller reads. The stream
becomes invalid when its owning session is disposed.

To move a message into another mailbox without changing it, take the bytes that the store holds:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.mbox");
foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
    if (session.TryReadOriginalMessage(reference, out byte[]? message)) {
        // Upload the message as it is.
    } else {
        EmailDocument document = session.ReadItem(reference).Document;
        // The store has no original of this item, so a new message has to be written from its fields.
    }
}
```

| Store | Original message |
| --- | --- |
| Mbox | Yes, without the `From ` separator, its escaping and the blank line between messages. |
| Maildir, EML and MIME files in a directory | Yes, the complete file. |
| EMLX | Yes, without the length and the property list. No for `.partial.emlx`, whose attachments are stored elsewhere. |
| DBX | Yes. |
| Zimbra TGZ | Yes for messages, no for contacts, appointments and tasks. |
| MSG and OFT files in a directory | No. They hold the fields of a message. |
| PST, OST, NSF and OLM | No. They hold the fields of a message. |

Line endings and header fields that a mail program added, such as `Status`, stay as they are stored. A message over
`MaxMessageBytes` throws `OfficeLimitExceededException`.

To go through the complete store, read one item at a time. `Diagnostics` lists what opening the store could not use:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
    EmailStoreItem item = session.ReadItem(reference);
    Console.WriteLine($"{item.Document.Subject}");
}

foreach (EmailDiagnostic diagnostic in session.Diagnostics) {
    Console.WriteLine($"{diagnostic.Severity}: {diagnostic.Code}: {diagnostic.Message}");
}
```

`EmailStore.DetectFormat` reads the header and uses the source name where the header is not enough. `Open` does the same:

```csharp
using OfficeIMO.Email.Store;

EmailStoreFormat format = EmailStore.DetectFormat("export.olm");
using EmailStore session = EmailStore.Open("export.olm");
```

## Supported inputs

| Format | Current contract |
| --- | --- |
| PST | ANSI and Unicode NDB stores, folders, contents tables, ordinary and associated items, named properties, attachments, and embedded messages. |
| OST | The supported PST-compatible NDB paths plus compressed blocks used by supported OST variants. Server-only or unmaterialized content cannot be recovered from an offline file. |
| OLM | Bounded Outlook for Mac ZIP/XML archives, folders, messages and typed items, and safe in-archive attachments. |
| EMLX | One Apple Mail EMLX item, including its RFC 5322/MIME message and supported XML property-list metadata. Partial files report that external Apple Mail content may be absent. Standalone and directory writers produce length-prefixed EML plus optional Apple property-list metadata. |
| Zimbra TGZ | Mailbox exports with or without `.meta` item descriptions, as TGZ or TAR: folders, messages, contacts, contact groups, appointments and tasks with flags, tags and dates. The archive is unpacked once into a private temporary file; items are read on demand. Tested with generated archives and four published exports of Zimbra test servers. |
| Mbox | Mboxo, mboxrd, mboxcl and mboxcl2 archives exposed through the common store session, folder, item, query, validation, and export contracts. Opening builds a bounded offset/summary index while retaining at most one decoded message; selected items are decoded on demand. |
| Mailbox directory | Lazy Apple Mail `.mbox/.../Messages/*.emlx`, Maildir `cur/new`, and directory trees of EML/MIME, MSG and OFT files, also mixed. MSG and OFT files give the same item kinds, read state, flags and dates as a PST; reading a damaged one throws `InvalidDataException`, and searches, exports and conversions report that item and go on. Reparse points are not followed. Other mail files, such as TNEF, PST or a single mbox file, are not read: the store has the warning `EMAIL_STORE_DIRECTORY_MAIL_FILES_NOT_READ` with their number. A directory without any message or mailbox folder but with other files has `EMAIL_STORE_DIRECTORY_NO_MESSAGES`. Both count as a loss in every export, conversion, split and merge. |

PST and OST MAPI properties use the same projections as MSG and OFT, so messages, appointments, contacts, tasks, journals, notes, recipients, attachments, and named properties do not acquire a second public model.

Folder metadata includes `SpecialFolderKind`, `IsRoleFromSource` (whether the store itself names that role), the MAPI
`ContainerClass`, and `IsSearchFolder`. Provider identifiers take precedence; language-dependent display-name
matching is an explicit fallback. Selected items expose `ContentAvailability`, separating requested parts that are
available, unavailable, or indeterminate. This matters for OST headers and other content that was never cached locally, and
for partial EMLX artifacts whose sibling content is absent.

PST/OST and mailbox-directory sessions are lazy. Mbox opening streams the aggregate once to build item offsets and
summaries, enforces the cross-item attachment budget, and does not retain decoded messages; selected entries are
decoded again on demand. Single EMLX input contains one item. OLM reads its complete bounded ZIP/XML archive once when
the session opens, one record at a time, and keeps the summaries; query, validation, and export then use the same session contracts.

An open mbox, OLM, EMLX, DBX or directory session throws `InvalidDataException` when a file changed after it was
indexed. Reading one item with `ReadItem` or `TryReadOriginalMessage` compares the length and last write
time of the file. If only the time is different, the content decides. A change that keeps both is not noticed there.
`ReadAll`, exports and conversions also compare the complete content of a store file when they start and end, and of each
single message file in a directory, and of each separate attachment file, before and after they read it.
`GetDurableSourceFingerprint` lets you do that yourself. A stream that is not a `FileStream` has no write time, and a
file written in the last few seconds can keep its time when it is written again, so there every item read compares the
complete content. Use a file path or `OpenSnapshot` to read many single items of a large store. PST, OST and NSF files
are read in place and never compared as a whole. `SaveAsMessages` and `SaveAsMailDirectory` check their length and last
write time after the last message.

## Inspect, validate, and recover

Inspection reads the already-built catalog. Validation depth is explicit, and orphan discovery never mutates or
"repairs" the source:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStoreInspectionReport inspection = session.Inspect();

EmailStoreValidationReport validation = session.Validate(
    new EmailStoreValidationOptions {
        Mode = EmailStoreValidationMode.Summaries,
        MaxItems = 100_000,
        VerifyStructuralIntegrity = true,
        MaxStructuralPages = 100_000,
        MaxStructuralBlocks = 100_000,
        MaxStructuralBytes = 1024L * 1024 * 1024
    });

EmailStoreRecoveryReport recovery = session.DiscoverRecoverableItems(
    new EmailStoreRecoveryOptions {
        MaxItemsScanned = 1_000_000,
        MaxRecoveredItems = 10_000
    });
```

`Shallow` validation covers the header, indexes, and folder catalog. `Summaries` selectively decodes browsing
properties. `FullItems` projects bodies, recipients, and attachment metadata/content according to reader options.
A configured limit produces an incomplete report, not a false corruption claim. Opt-in PST/OST structural
validation checks BBT/NBT page layout and ordering, page and block bounds, BIDs, signatures, CRCs, and 4K OST stored
and decoded lengths. Page, block, and byte ceilings are reported separately, including whether validation stopped
at a bound.

## Export and migration

Directory export writes one selected item at a time as EML, MSG, OFT, or TNEF and records a tab-separated
preservation manifest. Streaming mbox export writes a same-directory temporary file and commits it only after the
selected sequence completes:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStoreExportReport files = session.SaveAsMessages(
    "exported-mail",
    new EmailStoreExportOptions { Format = EmailFileFormat.OutlookMsg, MaxItems = 50_000 });

EmailStoreExportReport mailbox = session.SaveAsMbox(
    "exported-mail/archive.mbox",
    new EmailStoreMboxExportOptions { MaxItems = 50_000 });

EmailStoreExportReport maildir = session.SaveAsMailDirectory(
    "exported-mail/maildir",
    new EmailStoreMailDirectoryExportOptions {
        Format = EmailStoreMailDirectoryFormat.Maildir,
        MaxItems = 50_000
    });

EmailStoreExportReport appleMail = session.SaveAsMailDirectory(
    "exported-mail/apple-mail",
    new EmailStoreMailDirectoryExportOptions {
        Format = EmailStoreMailDirectoryFormat.Emlx,
        MaxItems = 50_000
    });

Console.WriteLine($"MSG: {files.ItemsWritten} written, {files.ItemsFailed} failed");
Console.WriteLine($"mbox: {mailbox.ItemsWritten} written, {mailbox.ItemsFailed} failed");
Console.WriteLine($"Maildir: {maildir.ItemsWritten} written, {maildir.ItemsFailed} failed");
Console.WriteLine($"Apple Mail: {appleMail.ItemsWritten} written, {appleMail.ItemsFailed} failed");
```

The messages of an mbox, Maildir, EMLX, DBX or Zimbra store are copied, not written again, in exports to EML,
EMLX, Maildir, mbox and Zimbra archives, so signatures stay valid. Only the header can change: Bcc recipients are left out unless
`IncludeBccHeader` is set, though mailbox trees and Zimbra archives keep them, and EML and mbox files get the read, flagged, answered and deleted state in `Status` and `X-Status`. `Mboxcl` and `Mboxcl2` files also get their `Content-Length`. Maildir, EMLX and Zimbra archives
keep the read state outside the message. When a DKIM or ARC signature covers a changed field, it is removed with a
warning, unless you chose `LossPolicy = OfficeLossPolicy.Fail` or a `SignatureMutationPolicy` yourself. A message without a changed field is the same byte for byte. The mbox variants `Mboxrd` and `Mboxcl2` give back every line;
`Mboxo` and `Mboxcl` cannot tell `From ` from `>From ` at the start of a line, so a signed message with such a line is a loss
there. In other messages the line is encoded, also in an attached message, and reported as `EMAIL_MBOX_CONTENT_CHANGED` where that is not possible. An mbox file also ends every line with LF. A signed message is still copied when only the line ends of attached
text change, because MIME treats them as line breaks and the signature stays valid; the report says so as information
(`EMAIL_MBOX_CONTENT_CHANGED`). A message without a signature is written again with base64, so its attachments stay the same byte for byte.
A single CR or LF among CRLF lines, or an attachment sent with `Content-Transfer-Encoding: binary`, would really change. A DKIM or ARC
message is then written again too and follows the rule above. An S/MIME or PGP message cannot be, so that is a loss. The same goes for a message
nested more than 128 levels deep that cannot be written again, because its attachments are not checked. A PST, OST, NSF, OLM or MSG file has no original to copy, so the same rule applies to every signed message there, and `SaveAsPst` reports the signature of an internet message as lost.

Output conversion uses `OfficeIMO.Email` and its explicit semantic-loss policy. By default a message that would lose
content is written and each loss is in the report. With `LossPolicy` set to `Fail` the export throws
`OfficeConversionException`, whose `Report` lists the losses: a directory export still writes the messages that lose
nothing, and an mbox export writes no file. Existing files are
replaced unless `FileConflict` is `Fail`. `Scope` picks the folder and items, `MaxItems` limits their number, `ContinueOnError`
decides whether a failed item stops the export, and `MaxOutputBytes` limits the whole export: going over it throws `OfficeLimitExceededException`. Per-item failures and fidelity warnings remain visible in the export report. Maildir export
creates `tmp`, `new`, and `cur`; when the destination file system cannot represent the `:2,` flag suffix, flags stay
in the preservation manifest, where OfficeIMO reads them back, and the report mentions it. Without the manifest they count as a loss. Each export replaces the manifest, so use a new directory for every Maildir export there. `EmailStoreEmlxWriter` is also public for writing
one EMLX artifact directly. An EMLX property list over 4 MB is not written, because the reader does not read one that
large: `EMAIL_EMLX_METADATA_TOO_LARGE` reports the retained Apple Mail values that are left out. Store export, mbox, recovery, merge, and split reports implement
`OfficeConversionReport`; inspect `Diagnostics` or call `ThrowIfLoss()` to distinguish approximations,
omissions, and failures. A single mbox file is checked while it is
still staged: under `Fail` it is not published when the selected sequence is truncated or any entry is not preserved.

## Create a Unicode PST

`EmailStorePstWriter` creates a new PST incrementally and commits it through a same-directory temporary file. It
does not append to or edit an existing PST:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStorePstWriter writer = EmailStorePstWriter.Create(
    "created.pst",
    new EmailStorePstWriterOptions { DisplayName = "Project archive" });

EmailStoreFolderId inbox = writer.AddFolder("Inbox", containerClass: "IPF.Note");
writer.AddItem(inbox, EmailDocument.Create()
    .Subject("Created without Outlook")
    .MessageClass("IPM.Note"));

EmailStorePstWriteReport report = writer.Complete();
Console.WriteLine($"{report.ItemsWritten} items written, loss reported: {report.HasLoss}");
```

The writer owns Unicode NDB allocation and indexes, Heap-on-Node property and table contexts, folders, ordinary
and associated items, recipients, attachments, embedded messages, named properties, and fixed or variable
multi-valued MAPI properties. It reuses `OfficeIMO.Email` item projection so appointments, contacts, tasks,
journals, notes, and messages do not acquire a PST-only property model. `AddFolder` can assign supported standard
roles such as Inbox, Sent Items, Outbox, Calendar, Contacts, Tasks, Drafts, and view folders; the writer emits their
store/default-folder EntryID properties so readers and Outlook do not have to guess from localized display names.

A fidelity warning prevents the final commit unless `LossPolicy` is `Report`. Examples include an attachment whose
payload was not retained, structured-storage metadata without its original compound payload, or a named property
whose source Name-to-ID mapping was unavailable. `Diagnostics` identifies the affected item or property without
including message or attachment content.

Writer cardinality state is disk-backed: block/allocation maps, NBT/BBT records, folder table rows, data-tree
indexes, and conversion mappings do not grow as retained managed lists. Configure a checkpoint path for durable
resume after cancellation or process interruption:

```csharp
using OfficeIMO.Email.Store;

const string checkpoint = "project-archive.pst.checkpoint";

using (EmailStorePstWriter writer = EmailStorePstWriter.Create(
    "project-archive.pst",
    new EmailStorePstWriterOptions { CheckpointPath = checkpoint, CheckpointInterval = 1_000 })) {
    // Add folders and items. Disposing an incomplete writer preserves its latest checkpoint.
}

using EmailStorePstWriter resumed = EmailStorePstWriter.Resume(checkpoint);
// Continue from the integrity-checked committed item boundary, then call Complete().
```

Resume truncates writer-owned working files to the last committed checkpoint before accepting more items. Normal
completion removes the checkpoint and temporary journals. `Abandon` or `DeleteCheckpoint` removes only the exact
writer-owned artifacts associated with that checkpoint.

`ProjectedLength` is an upper bound of the file `Complete()` would produce now, including the folder tables,
indexes and allocation maps written at completion. Progress reports the same figure until the PST is committed.
With `MaxOutputBytes` set, an item or folder that would take it past the limit is taken back and the add throws
`OfficeLimitExceededException`; the writer stays usable and the completed file stays within the limit. The limit
has to leave room for an empty PST, about 272 KB. Splitting an export is then a matter of completing the current
file and continuing in a new one:

```csharp
using OfficeIMO;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

var options = new EmailStorePstWriterOptions { MaxOutputBytes = 50L * 1024 * 1024 * 1024 };
int part = 1;
EmailStorePstWriter writer = EmailStorePstWriter.Create($"archive {part}.pst", options);
try {
    EmailStoreFolderId inbox = writer.AddFolder("Inbox", containerClass: "IPF.Note");
    foreach (string path in Directory.EnumerateFiles("messages", "*.eml")) {
        using EmailDocument message = EmailDocument.Load(path);
        try {
            writer.AddItem(inbox, message);
        } catch (OfficeLimitExceededException) {
            writer.Complete();
            writer.Dispose();
            writer = EmailStorePstWriter.Create($"archive {++part}.pst", options);
            inbox = writer.AddFolder("Inbox", containerClass: "IPF.Note");
            writer.AddItem(inbox, message);
        }
    }
    writer.Complete();
} finally {
    writer.Dispose();
}
```

`MaxItems` and `MaxFolders` throw the same exception and also leave the writer usable.

## Mutate an existing Unicode PST

`EmailStorePstMutationTransaction` is a separate, explicit API for changing an existing Unicode PST. It locks the
source, stages folder and item operations, builds a replacement through the same managed writer, reopens and
verifies the complete folder set and item semantics, optionally commits a byte-for-byte backup, and only then
atomically replaces the source:

```csharp
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

using EmailStorePstMutationTransaction mutation =
    EmailStorePstMutationTransaction.Open(
        "archive.pst",
        new EmailStorePstMutationOptions {
            BackupPath = "archive.before-mutation.pst"
        });

EmailStoreFolderId projectFolder = mutation.CreateFolder("Project", mutation.RootFolderId);
EmailStoreItemId newItem = mutation.AddItem(projectFolder, EmailDocument.Create()
    .Subject("Added through a verified rewrite")
    .MessageClass("IPM.Note"));

EmailStoreItemReference existing = mutation.EnumerateItems().First();
mutation.MoveItem(existing.Id, projectFolder);

EmailStorePstMutationReport mutationReport = await mutation.CommitAsync();
EmailStoreItemId rewrittenItemId = mutationReport.ItemIdMap[newItem];
```

The transaction can create, rename, move, and recursively delete non-mandatory folders; add, replace, move, and
copy items and folder subtrees; apply typed or raw MAPI property patches; add, replace, or remove attachments; apply
one patch to a query-selected batch; and move items between normal and associated contents. `DryRun()` returns an
immutable, value-free operation plan before any file is written. Disposing without a commit leaves the source
byte-for-byte unchanged. A no-op commit does not rewrite it. The transaction also detects source length or timestamp
changes before replacement. It holds both the source read handle and a physical-file operating-system lock through
staging and replacement. The lock coordinates participating OfficeIMO processes across path aliases and user profiles
without creating a predictable sidecar file. The final replacement remains an atomic filesystem operation; software
that does not participate in the OfficeIMO lock must coordinate its own simultaneous replacement of the same path.
Windows and writable Linux sources keep ordinary readers available through byte-range locks. macOS, read-only Linux
sources, and filesystems without open-file-description locking use a conservative exclusive source lock, so ordinary
path-based readers can be temporarily blocked until the mutation transaction is committed or disposed.

`CommitAsync` performs the staging flush and optional backup copy with asynchronous file I/O and cancellation. PST
serialization and semantic comparison are ordered, stateful phases and remain synchronous; the API does not disguise
them with a worker-thread wrapper. Use `Commit()` when a fully synchronous workflow is preferable.

This is a verified semantic rewrite, not in-place NDB allocation-map editing. PST folder and item identifiers change,
so the report returns old/transaction-local to rewritten ID mappings. ANSI PST and OST inputs are rejected. Mandatory
folders cannot be renamed, moved, or deleted. Dynamic search-folder definitions cannot be regenerated; unsupported
search or writer fidelity is a blocking diagnostic while `lossPolicy` remains at its safe default, `OfficeLossPolicy.Fail`. Applications
may opt into a known lossy static projection with `lossPolicy: OfficeLossPolicy.Report`, but verification of the resulting semantic
contents remains enabled unless explicitly disabled. Standard source-identified default-folder roles are rewritten
and verified as EntryID-backed roles, not merely as matching names. Items cannot be added or moved into the
writer-owned search folder because its contents are computed rather than authored as ordinary rows. Verification also
rejects any writer-seeded folder that was not mapped from the intended source and transaction state.

## Convert OST or another store to a new PST

Conversion opens the source read-only and always writes a different destination:

```csharp
using OfficeIMO.Email.Store;

using EmailStore mailbox = EmailStore.Open("mailbox.ost");
EmailStorePstExportReport report = mailbox.SaveAsPst(
    "mailbox-converted.pst",
    new EmailStorePstExportOptions {
        Scope = { IncludeAssociatedItems = true, IncludeOrphanedItems = true },
        CheckpointPath = "mailbox-converted.pst.checkpoint",
        CheckpointInterval = 1_000,
        KeepCheckpoint = true
    });
Console.WriteLine($"{report.ItemsWritten} converted, {report.ItemsSkipped} skipped, loss reported: {report.HasLoss}");
```

The same API accepts every format supported by `EmailStore`. Search-folder results can be copied as static
folders, but their dynamic query definitions are not regenerated. Content that was never cached in an OST cannot
be recovered from the offline file. The report includes inspected, converted, and skipped item counts, together
with reader, conversion, and writer diagnostics. `WasTruncated` means the item limit left more source references
unprocessed. A run that exhausts the selection exactly at the limit is complete. The default `LossPolicy` blocks
publication when the limit truncates a conversion or source diagnostics identify unreadable content. Verification
accepts values the PST writer has to create, such as a message class and recipient-table defaults, only where
the source has none, so plain mbox, EMLX and Maildir messages convert with the default settings. Flagged,
answered and forwarded messages keep that state as Outlook properties; a message both answered and forwarded keeps only
the answer. Inline images stay linked to the HTML body, and an attached message is stored as an item. Source state a
PST item cannot hold still stops the conversion: the deleted flag, the junk mark, unknown Apple Mail metadata, and an
attached message that is signed, encrypted or does not match its source. Set `LossPolicy` to `Report` to convert those
messages and get each loss in the report.

Values Apple Mail keeps for its own use don't stop the conversion: `conversation-id`, `date-last-viewed`,
`original-mailbox`, `remote-id`, the "not junk" mark and undocumented flag bits. The report lists them with
their values as information. The other exports treat them the same way. When a report reaches `MaxDiagnostics`, informational entries are left out before any loss.

A migration checkpoint atomically carries the PST writer state, privacy-safe exact source identity, source catalog,
options fingerprint, folder mapping, item counts, provenance journal, and verification progress. Resume rechecks the
complete source before continuing, rejects same-length byte changes and option/destination changes, truncates only its
own working files to committed lengths, and skips the already committed deterministic source prefix without duplicating
items. The same contract is exercised for PST, OST, OLM, EMLX, Mbox, and mailbox-directory inputs. Choose
`KeepCheckpoint = false` when cancellation or failure must delete the checkpoint and writer-owned staging files.
If an older checkpoint mapped an ordinary folder into a built-in PST folder, resume reports that conflict.
Use `EmailStorePstWriter.DeleteCheckpoint` to discard the incompatible checkpoint before restarting.

Conversion verification is enabled by default. The writer produces a same-directory staging PST, reopens it, and
compares every written item under the semantic migration profile before committing the destination. Check both the
migration disposition and the verification result to establish whether the selection was covered and the written
items matched. Conversion, merge, and split operations using the same local application-data profile reserve their
output entries against one another. If a destination or requested manifest is busy, publication fails and can be
retried. The writer installs a requested manifest before committing the PST.
If the PST commit fails, it attempts to restore the prior manifest or remove the newly created one. Verification uses an
ephemeral HMAC key by default.
An optional TSV manifest can use a caller-supplied HMAC key for repeatable auditing. It contains
ordinals, statuses, keyed digests, an aggregate digest, and keyed HMAC tokens for differing canonical paths—never
subjects, addresses, filenames, content, arbitrary named-property names, raw difference paths, or store IDs.

## Migrate an Outlook PST to Thunderbird

Use the verified migration API when the destination is Thunderbird Local Folders. It creates a new bundle with
one mbox file per ordinary Outlook folder and a sibling `.sbd` directory when the folder has children. Empty
folders get empty mailbox files. `SaveAsMboxTree` and `SaveAsMaildirTree` write
the portable trees for other mail programs.

```csharp
using OfficeIMO;
using OfficeIMO.Email.Store;

var options = new EmailStoreThunderbirdMigrationOptions { LossPolicy = OfficeLossPolicy.Report };
EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration("Outlook.pst", "ImportedMail", options);
if (plan.CanMigrate) {
    EmailStoreThunderbirdMigrationReport migration = EmailStore.MigrateToThunderbird("Outlook.pst", "ImportedMail", options);
    Console.WriteLine($"Published: {migration.IsCommitted}, written: {migration.ItemsWritten}, skipped: {migration.ItemsSkipped}");
}
```

The original PST is read-only. By default, `Fail` keeps known conversion loss, missing source coverage, and
items beyond the selected budget from being published. The plan reports folder names that must change to fit
Thunderbird's filename rules and checks whether the selected policy accepts that change. Use `Report` to publish a
verified output with explicit loss diagnostics. Ordinary folder entries are the selection. Virtual Outlook search folders, folder-associated
configuration, and orphan discovery are separate workflows. Native message metadata that has no portable
representation is reported. With `Report`, the migration keeps the message and attachments when a
native address has no resolved SMTP mailbox. It reports the omitted envelope field and records the loss in
the manifest. An archived message can therefore have incomplete originator information. The export can
retain Bcc and is intended for private archives.

The plan reports the sibling directory where a durable checkpoint is kept after interruption. If the run stops
before that checkpoint exists and the destination is still absent, start a fresh migration. To resume from a
checkpoint or reconcile an existing bundle, reuse the same source, destination, loss policy and item budget. Leaving `LossPolicy`
unset is not the same as setting it to `Fail`, because only the second refuses messages whose DKIM signature would be removed.

```csharp
using OfficeIMO;
using OfficeIMO.Email.Store;

var resume = new EmailStoreThunderbirdMigrationOptions { LossPolicy = OfficeLossPolicy.Report, Resume = true };
EmailStoreThunderbirdMigrationReport migration = EmailStore.MigrateToThunderbird("Outlook.pst", "ImportedMail", resume);
EmailStoreThunderbirdMigrationVerification verification = EmailStore.VerifyThunderbirdMigration("ImportedMail");
Console.WriteLine($"Published: {migration.IsCommitted}, verified: {verification.IsSuccessful}");
```

Resume checks the entire persisted PST fingerprint and the committed output before trimming any uncommitted tail.
Attachment limits are applied to each message, including embedded messages, so a resumed read uses the same limits.
Reopening the staged result reconciles the folder hierarchy, every written mbox frame, subject, Message-ID, message
date, portable envelope addresses, readable plain-text and HTML bodies, native Thunderbird flags, and top-level
by-value attachment hashes. The manifest records folder and source item identifiers, counts, flags, hashes, and
coverage and loss codes. It retains source delivery times as UTC timestamps alongside the mailbox files.
Final publication moves the verified bundle into the new destination as a unit.

Keep the verified bundle intact. With Thunderbird closed, copy the mailbox files and `.sbd` directories from the
bundle's `Local Folders` directory into a dedicated Local Folders archive folder in the destination profile.
Thunderbird builds its own `.msf` indexes when opened. The manifest stays with the verified bundle. For shell and
PowerShell examples, see the [OfficeIMO.Tool commands](../../OfficeIMO.Tool/README.md#verified-outlook-mailbox-migration)
and [native Outlook qualification](../../../Build/Email/README.md).

## Merge multiple stores into one PST

`MergeToPst` accepts PST, OST, OLM, standalone EMLX, and mailbox-directory sources through one reusable engine:

```csharp
using OfficeIMO.Email.Store;

EmailStorePstMergeReport report = EmailStore.MergeToPst(
    new[] {
        new EmailStoreMergeSource("current.ost", "Current mailbox"),
        new EmailStoreMergeSource("archive.pst", "Archive"),
        new EmailStoreMergeSource("Outlook for Mac.olm"),
        new EmailStoreMergeSource("Apple Mail")
    },
    "combined.pst",
    new EmailStorePstMergeOptions {
        FolderMode = EmailStoreMergeFolderMode.SeparateSourceRoots,
        Deduplicate = true,
        MaxRetries = 2
    });
Console.WriteLine($"{report.ItemsWritten} written, {report.DuplicateItems} duplicates, {report.ItemsSkipped} skipped, loss reported: {report.HasLoss}");
```

Folder modes preserve isolated source roots, merge equal folder paths, or flatten items. Deduplication uses a
bounded on-disk hash index and a keyed semantic content fingerprint; associated items remain in a separate domain.
Transient source-open and item-read I/O failures are retried, including deferred attachment reads for fingerprints.
Permanently unreadable sources and items follow the continuation policy. Writer and deduplication index failures
abort publication. Merge reopens the staged PST and compares each written item with its source fingerprint.
An unreadable, missing, or incorrectly filed item or an unverifiable default-folder role blocks publication.
Merge can publish readable items with semantic differences. In that case, `Verification.IsSuccessful` is false
and `HasLoss` is true. The report's `WasTruncated` indicates that the item budget limited the merge. Each source
report identifies whether the limit stopped or prevented enumeration of that source.

## Read Outlook folder-associated data and reminders

`ReadAssociatedData` scans only folder-associated information tables and returns one bounded catalog. It includes
lossless master-category lists, roaming XML/dictionaries, view envelopes, opaque rule-organizer streams with stable
fingerprints, search-folder definitions and folder flags, and folder user-property definitions:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStoreAssociatedDataCatalog data = session.ReadAssociatedData(
    new EmailStoreAssociatedDataOptions { MaxItems = 10_000 });

EmailStoreCategoryList categories = data.CategoryLists.Single().CategoryList!;
categories.Set("Customer", color: 7, keyboardShortcut: 1);

EmailStoreAssociatedItem? calendarOptions =
    data.FindEffectiveConfiguration("IPM.Configuration.Calendar");
```

Typed editors preserve XML elements and attributes they do not understand. Rule, view, and search-folder bytes stay
available when OfficeIMO cannot decode their complete grammar. Folder `Mapi` bags are detached read snapshots; writes
still require an explicit mutation transaction.

`GetReminders` builds a bounded offline reminder queue at an explicit `AsOf` time. It reports whether each signal came
from `PidLidReminderSignalTime`, the reminder time, or an appointment start-minus-delta calculation. Deleted, Junk,
Drafts, Outbox, conflict, failure, and sync folders are excluded by default and can be included explicitly.

`BuildConversationGraph` combines Internet message IDs/references, Outlook conversation IDs/index roots, and meeting
or task lifecycle identifiers. Subject-only edges are marked heuristic rather than silently treated as authoritative.

## Recover, compact, and split PST data

`SaveRecoverableItemsAsDirectory` exports each readable indexed or orphaned item independently and writes a
provenance manifest, so one corrupt item does not invalidate earlier output when continuation is enabled.

Compaction and split are plan-first operations:

```csharp
using OfficeIMO.Email.Store;

using EmailStore session = EmailStore.Open("archive.pst");
EmailStorePstCompactionPlan compact = session.PlanPstCompaction("archive.compact.pst");
if (compact.IsExecutable) {
    EmailStorePstExportReport report = session.CompactToPst("archive.compact.pst");
    Console.WriteLine($"Verified: {report.Verification?.IsSuccessful}, {report.SourceBytes - report.WriteReport.BytesWritten} bytes smaller");
}

EmailStorePstSplitPlan split = session.PlanPstSplit(
    "archive-part.pst",
    new EmailStorePstSplitOptions { MaxEstimatedBytesPerPart = 10L * 1024 * 1024 * 1024 });
if (split.IsExecutable) {
    EmailStorePstSplitReport report = session.ExecutePstSplit(split);
    Console.WriteLine($"{report.Parts.Count} parts, successful: {report.IsSuccessful}");
}
```

Compaction always writes a distinct PST, reopens it, and semantically verifies every selected item. Split selection can
use a query; each part is staged and verified before the complete output set is committed, with rollback
protection for replaced destinations. Part sizes are estimates until serialization completes.

## Limits and attachment retention

Reads are bounded before large structures are retained. Applications can narrow source bytes, nodes, folders, items, properties, attachments, archive entries, XML characters, and embedded-message depth:

```csharp
using OfficeIMO.Email.Store;

var options = new EmailStoreReaderOptions {
    MaxInputBytes = 2L * 1024 * 1024 * 1024,
    MaxItems = 100_000,
    RetainAttachmentContent = false,
    IncludeAssociatedItems = false
};

using EmailStore session = EmailStore.Open("archive.ost", options);
```

`RetainAttachmentContent = false` leaves attachment content out of the items. Use `ReadItem` with
`EmailStoreItemReadOptions.PreferStreamingAttachmentContent = true` to open it as a stream when it is needed.

Set `PstPassword` only when a protected PST requires checksum validation. Passwords are not logged or copied into results. Protected PSTs remain readable after validation, but mutation rejects them because the managed writer cannot preserve the protection. Caller-owned streams must be readable and seekable; reads restore the original stream position and leave the stream open.

## Boundaries

- This API area owns store/container traversal, typed query/paging, associated Outlook data, reminders, conversation graphs, bounded recovery export, verified compaction/split, Mbox session projection, EMLX/Maildir output, new Unicode PST creation, verified conversion/merge, and verified atomic rewrite mutation of existing Unicode PST files.
- `OfficeIMO.Email` owns EML/MIME, MSG/OFT, TNEF, aggregate mbox, iCalendar, vCard, MAPI models, and item serialization.
- `OfficeIMO.Reader.Email` owns optional Reader registration and rich-result projection for individual artifacts, stores, and OAB data.
- ANSI PST mutation, OST mutation/writing, in-place PST append/editing or repair, password/encryption authoring, OLM authoring, Outlook profiles and autocomplete caches, Exchange synchronization, cloud download, and server-side recovery remain outside this API area.
- The writer currently emits Unicode PST files. It does not emit ANSI PST or OST files, and one data tree is limited to 4 GiB.
- Synthetic always-on gates cover deterministic round trips, malformed MIME/TNEF/compound input, memory budgets,
  source-bound migration checkpoints, merge/deduplication, and scale. The libpff gate independently opens and exports
  a generated PST and validates subject, body, and attachment content; the classic Outlook gate mounts the store and
  reads folder, recipient, body, and attachment metadata; and the ScanPST gate performs a no-repair validation and
  requires the source bytes to remain unchanged. These gates are opt-in so
  normal builds remain dependency-free; private PST/OST corpus tests are also opt-in and retain aggregate evidence only.

## Targets and dependencies

- Targets: `netstandard2.0`, `net10.0`; `net472` is included when building on Windows.
- External runtime parser/writer dependencies: none.
- Direct first-party dependencies of the unified package: `OfficeIMO.Core` and `OfficeIMO.Rtf`.
- `OfficeIMO.Email` carries Microsoft's `System.Text.Encoding.CodePages` compatibility package for legacy message
  encodings; no Outlook installation, native component, or third-party PST/OST/OLM parser is used.

See the [OfficeIMO.Email package overview](../README.md) for related formats and Reader adapters.
