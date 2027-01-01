# OfficeIMO.Reader package family

OfficeIMO.Reader is the read-only extraction API shared by selective format adapters. `OfficeIMO.Reader.Core` owns
contracts, routing, limits, normalized results, processors, and custom-handler registration. It deliberately contains
no Word, Excel, PowerPoint, Email, PDF, image, or other format engine.

## Choose packages by data type

Install the adapters an application actually uses. Every adapter brings Core and its owning format package:

| Need | Package |
| --- | --- |
| Contracts, plain text, custom handlers | `OfficeIMO.Reader.Core` |
| Word | `OfficeIMO.Reader.Word` |
| Excel | `OfficeIMO.Reader.Excel` |
| PowerPoint | `OfficeIMO.Reader.PowerPoint` |
| Publisher source stories and page inventory | `OfficeIMO.Reader.Publisher` |
| Markdown | `OfficeIMO.Reader.Markdown` |
| Microsoft Access inventory and selected local tables | [OfficeIMO.Reader.Access](../Sources/OfficeIMO.Reader.Access/README.md) |
| Compiled HTML Help topics, contents and resources | [OfficeIMO.Reader.Chm](../Sources/OfficeIMO.Reader.Chm/README.md) |
| Email, Outlook stores, and OAB | `OfficeIMO.Reader.Email` |
| PDF | `OfficeIMO.Reader.Pdf` |
| ZIP, 7z, CAB, TAR and supported compressed archive members | `OfficeIMO.Reader.Archives` |
| Every local managed adapter | `OfficeIMO.Reader.All` |

Other `OfficeIMO.Reader.*` packages follow the same rule. The former `OfficeIMO.Reader` convenience package is
retired; there is no compatibility package with that identity. Public namespaces remain `OfficeIMO.Reader`.

## Build a selective reader

```powershell
dotnet add package OfficeIMO.Reader.Word
```

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddWordHandler()
    .MaxConcurrentReads(4)
    .Build();

foreach (ReaderChunk chunk in reader.Enumerate("Policy.docx", new ReaderOptions {
    MaxChars = 8_000,
    ComputeHashes = true
})) {
    Console.WriteLine(chunk.Location.HeadingPath ?? chunk.Location.Path);
    Console.WriteLine(chunk.Markdown ?? chunk.Text);
}
```

`OfficeDocumentReader.Default` is an empty immutable Core reader. A format becomes available only after its adapter
package is installed and registered on a builder. This keeps reader instances isolated and prevents a supposedly
small Core install from hiding a complete document-engine graph.

## Build a broad reader intentionally

```powershell
dotnet add package OfficeIMO.Reader.All
```

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddAllOfficeIMOHandlers()
    .MaxConcurrentReads(4)
    .Build();

foreach (ReaderSourceDocument source in reader.EnumerateFolderDocuments(
    "KnowledgeBase",
    new ReaderFolderOptions {
        Recurse = true,
        DeterministicOrder = true,
        MaxTotalBytes = 500L * 1024 * 1024
    },
    new ReaderOptions { MaxChars = 4_000, ComputeHashes = true })) {
    Console.WriteLine($"{source.Path}: {source.ChunksProduced} chunks");
}
```

A folder has no file limit unless you set `MaxFiles`. When a folder then holds more supported files, the last document
and chunk carry a warning that names the limit. `ReaderOptions.CreateSafeIngestion()` limits a folder to 10,000 files.

All composes every in-repository local managed adapter. OCR engines, external processes, network clients, hosted
providers, and native tools remain explicit host choices and are not pulled into All.

## Result contracts

- `Enumerate(...)` returns deterministic `ReaderChunk` sequences for indexing and RAG.
- `ReadDocument(...)` returns the stable rich result with pages, blocks, tables, links, forms, assets, visuals, OCR
  candidates, metadata, and structured diagnostics.
- Async path, stream, byte, folder, and bounded batch APIs preserve cancellation, ordering, input limits, and
  caller-owned stream lifetime.
- `ReadDocument(...).ExtractStructured(...)` and `ReadHierarchical(...)` provide bounded structured records and hierarchy-aware RAG leaves.
- Ordered processors can normalize or filter every rich result in one immutable reader instance.

The detailed API guide and package-ownership rules are in [Sources/OfficeIMO.Reader.Core/README.md](../Sources/OfficeIMO.Reader.Core/README.md). Open Reader and document-intelligence work is tracked in the repository [roadmap](Roadmap/reader.md).

## Inspect review and saved content


Enable native inspection on rich document or structured reads:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

OfficeDocumentReadResult inspected = reader.ReadDocument("Review.docx", new ReaderOptions {
    Inspection = new ReaderInspectionOptions {
        MaxRecords = 4096,
        MaxCharacters = 1_000_000
    }
});

foreach (OfficeDocumentMetadataEntry entry in inspected.Metadata) {
    if (entry.Category == OfficeDocumentInspectionCategories.Comment)
        Console.WriteLine($"{entry.Value} ({entry.SourceObjectId})");
}
```

Format owners supply comments and replies, revision text, authored formulas with saved caches, hidden source state, inert package descriptors, and bounded content-safety observations where supported. Located metadata keeps native identifiers and semantic attributes through `ExtractStructured`, JSON, and nested document results. Coverage entries state the requested flags, selection, native profile, and omissions. Formula inspection reads stored values without recalculation; package and safety observations do not validate signatures or execute content.

`Inspection` is null by default. Its options are snapshotted, and record/character budgets span nested, folder, and batch reads. Exceeding an inspection or native safety admission ceiling throws terminal `OfficeLimitExceededException`; ordinary malformed inputs retain the existing recoverable per-file behavior. Unicode and concealment observations are heuristic evidence. See [migration guidance](Migration/3.5-and-earlier.md#typed-inspection-resource-failures) for the typed native owner exception.

The six content flags default to true when inspection is enabled: `IncludeComments`,
`IncludeRevisions`, `IncludeFormulas`, `IncludeVisibility`, `IncludePackageContent`,
and `IncludeContentSafety`. Disable individual flags to omit that work. `MaxRecords`
defaults to 4,096, including coverage records; `MaxCharacters` defaults to one million
and counts retained names, values and attributes. Both must be positive. These are
inspection-output budgets, not a bound on every allocation made by the format loader.

`IncludePackageContent` requests original-package structural observations in Word,
Excel and PowerPoint loaders, plus their inert payload/VBA descriptors. The metadata
records its physical source scope and whether that import route captured a report.
Presence of a macro or signature part does not establish execution or signature
validity. Format-specific parser limits and qualified profiles still apply.

Inspection uses the existing document metadata transport and does not introduce a
new schema version or a dependency on FileInspectorX. The format owners and Reader
adapters remain independently usable; mapping their evidence into another product
and selecting that product's package graph are separate integration decisions.

## Find content by page


Page-aware reading stays on `OfficeDocumentReadResult`; it is not a separate conversion path. A format adapter
populates `Pages`, and Reader Core provides shared location, search, and page-scoped Markdown helpers:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReadResult document = new OfficeDocumentReaderBuilder()
    .AddWordHandler(new ReaderWordOptions { IncludePageLocations = true })
    .Build()
    .ReadDocument("Policy.docx");

OfficeDocumentSearchResult matches = document.Search("retention period");

foreach (OfficeDocumentSearchHit hit in matches.Hits) {
    Console.WriteLine(hit.Block.Text);
    foreach (OfficeDocumentPageLocation location in hit.Pages) {
        Console.WriteLine(location.Display); // for example: Page 5 of 20
    }
}

string pageMarkedMarkdown = document.ToPageMarkedMarkdown();
string text = document.GetText();
IReadOnlyList<OfficeDocumentPageText> pageText = document.GetPageText();
```

`Search` matches literal text by default. Ranked mode returns one hit per block, best first, scored with BM25 over
Unicode (UAX #29) words with NFKC normalization and case folding; words in the heading path weigh double. Queries
accept `"quoted phrases"`, `prefix*`, `OR` and parentheses, and adjacent words must all match under the default `Ranking.DefaultOperator = And`; set it to `Or` to match any one of them. A nonempty query with no
searchable words, or no ranked match, falls back to literal search, which `Ranked` on the result reports.

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReadResult document = new OfficeDocumentReaderBuilder()
    .AddWordHandler(new ReaderWordOptions { IncludePageLocations = true })
    .Build()
    .ReadDocument("Policy.docx");

OfficeDocumentSearchResult ranked = document.Search("\"retention period\" OR archiv*",
    new OfficeDocumentSearchOptions { Mode = OfficeDocumentSearchMode.Ranked });
foreach (OfficeDocumentSearchHit hit in ranked.Hits) {
    Console.WriteLine($"{hit.Score:F3} {hit.Block.Text}"); // hit.Highlights holds every matched range
}

// Index chunks once and query them repeatedly.
var index = new ReaderChunkSearchIndex(document.Chunks);
ReaderChunkSearchResult chunks = index.Search("retention");
```

Page boundaries are not equally authoritative in every source format:

| Format | Page provenance | Reader behavior |
| --- | --- | --- |
| PDF | `Native` | Uses fixed pages and source geometry from the PDF logical model. |
| Word | `Computed` | Opt-in best-effort pagination through the OfficeIMO.Word layout engine. |
| RTF | `ExplicitBreak` | Opt-in reconstruction from explicit/saved page and section-break hints; automatic overflow is not calculated. |

Use `document.GetPageProvenance()` when page accuracy affects citations. `GetPageMarkdown()` returns separate
page values, while `ToPageMarkedMarkdown()` produces one portable Markdown string with HTML page markers.
`GetText()` follows the same canonical source order, emits structured table cells separated by tabs,
and avoids duplicate block, chunk and table projections. `GetPageText()` returns only observed page-like
containers, with their original page metadata and provenance. These projections do not reopen the source.
The original document-wide `Markdown`, `Blocks`, and `Chunks` remain available on the same result.

For dependency-free plain text and an explicit unknown-payload fallback:

```csharp
using OfficeIMO.Reader;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddPlainTextHandlers()
    .Build();
```

For source code, `AddSourceCodeHandler()` reads common programming, scripting and configuration files
(`.cs`, `.ps1`, `.psm1`, `.py`, `.js`, `.ts`, `.java`, `.go`, `.rs`, `.c`, `.cpp`, `.h`, `.sql`, `.sh`, `.ini` and more):

```csharp
using OfficeIMO.Reader;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddPlainTextHandlers()
    .AddSourceCodeHandler()
    .Build();

OfficeDocumentReadResult script = reader.ReadDocument("deploy.ps1");
string? language = script.Metadata.FirstOrDefault(entry => entry.Id == "source-code-language")?.Value; // "powershell"
```

`Text` keeps the source verbatim with LF line breaks. `Markdown` wraps each chunk in a fenced block tagged with the
language, using a longer fence when the code itself contains backticks. Chunks split on line boundaries and carry
their start and end lines. The `source-code.document` metadata reports the language (with its display name and
whether the extension, a conventional file name or a `#!` line identified it) and the line count. Extensionless files
named by convention, such as `Dockerfile`, `Containerfile`, `Makefile`, `Jenkinsfile`, `Gemfile`, `Rakefile` and
`Vagrantfile`, are read as their language, including in folder reads. Other extensionless scripts whose first line is a
shebang such as `#!/usr/bin/env python3` are routed to this handler by content detection. Decoding follows the
plain-text rules below; input containing NUL bytes outside UTF-16 or UTF-32 is refused with
`InvalidDataException`. JSON, YAML, TOML, XML, Markdown, CSV, HTML, LaTeX and the other structured formats stay with
their own readers; this handler does not claim their extensions. `AddAllOfficeIMOHandlers()` includes it.

`OfficeDocumentReader.Default` intentionally has no format handlers. This keeps Core honest: adding a format is an
explicit package and builder decision, while every built reader remains immutable and instance-scoped.

## Incremental ingestion


Use `Enumerate` when a consumer can process and discard one chunk at a time:

```csharp
using OfficeIMO.Reader;

var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().Build();
var options = ReaderOptions.CreateSafeIngestion();
options.ComputeHashes = false;

foreach (ReaderChunk chunk in reader.Enumerate("large.txt", options)) {
    IndexChunk(chunk);
}

static void IndexChunk(ReaderChunk chunk) => Console.WriteLine(chunk.Id);
```

`EnumerateAsync` provides asynchronous pull and backpressure on .NET 8 and .NET 10.
Plain text supports paths and forward-only streams. CSV and Excel provide incremental path output through
their existing row-extraction engines. Excel still opens the owning workbook model and metadata; incremental
output avoids building the complete Reader result graph. Other handlers use a materialized fallback.
Check `SupportsIncrementalPath` and `SupportsIncrementalStream` in `Capabilities`.

Document processors require a complete result and therefore use the materialized path. Source hashing reads
the entire source before output; forward-only inputs use a materialized fallback to preserve the source hash.
Disable `ComputeHashes` for earliest first-chunk delivery. Dispose the
enumerator when stopping early. A seekable stream reads from the beginning and restores its original position;
a forward-only stream starts at its current position. The caller keeps stream ownership and must keep its
input stable during enumeration. Content-first routing uses the snapshot-based materialized contract.

## Bound a batch by source bytes


Set `ReaderBatchOptions.MaxTotalBytes` to bound the combined source lengths accepted by a batch.
When set, reads run in input order so each native owner receives the remaining allowance;
`MaxDegreeOfParallelism` remains an upper bound. Per-file and registered default limits still apply.
Directory packages use their native bounded reader and snapshot length.

`ReadDocumentsAsCompletedAsync` reports a source that does not fit
as a failed outcome and continue with the remaining sources. `ReadDocumentsAsync` throws instead.
The other operation budgets still span the complete batch; terminal safety limits retain their
existing behavior.

## Branch on failed inputs


Resilient batch and folder reads keep going when one input fails and report a stable code for it, so a caller can
treat a missing password differently from a damaged file without matching exception types or messages:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
await reader.ReadDocumentsAsCompletedAsync(
    Directory.EnumerateFiles("inbox"),
    outcome => {
        if (outcome.Succeeded) return;
        string action = outcome.ErrorCode switch {
            ReaderErrorCodes.PasswordRequired or ReaderErrorCodes.InvalidPassword => "ask for the password",
            ReaderErrorCodes.InvalidContent => "quarantine",
            _ => "retry later"
        };
        Console.WriteLine($"{outcome.Path}: {outcome.ErrorCode} -> {action}");
    },
    new ReaderOptions { OpenPassword = "shared-secret" });
```

`ReaderDocumentReadOutcome.ErrorCode` is set for every failed `ReadDocumentsAsCompletedAsync` outcome.
Folder reads set `ReaderSourceDocument.ErrorCode` and `ReaderIngestFileResult.ErrorCode` on files skipped because
reading them failed; files skipped by a folder byte budget have no code. Single-document reads keep throwing; pass the
exception, and for a file its path and options, to `reader.ClassifyReadError(exception, path, options)` to get the same
code.

`ReaderErrorCodes` defines `password-required`, `invalid-password`, `unsupported-encryption`, `permission-denied`,
`unsupported-format`, `invalid-content`, `timeout`, `not-found`, `access-denied`, `io-error` and `read-failed`.
Codes are never renamed; treat a code you do not recognize as `read-failed`. The PDF, OpenDocument and email-store
handlers map their engines' password and encryption failures. The Office engines mark a password that did not verify,
which Reader reports as `invalid-password`; damaged encrypted content that fails its integrity check after the right
password stays `invalid-content`. Without `OpenPassword`, a failed Word, Excel or PowerPoint file that the encryption
detection below finds encrypted is reported as `password-required`. Legacy `.doc` files are not decrypted, so a wrong
password for one keeps the general code. A custom handler maps its own exceptions with
`ReaderHandlerRegistration.ClassifyReadError`. Caller errors such as invalid arguments or options
still throw.

A file over a limit fails alone, and the other files are still read. Only a budget you set for the whole operation ends
it, and the results finished before that stay available. `ReadDocumentsAsync` returns every result or throws
`ReaderBatchReadException` after reading all files; its `Outcomes` hold the finished results and the failures. It keeps
all results in memory, so use `ReadDocumentsAsCompletedAsync` for thousands of files.

`officeimo reader folder` writes each readable file as soon as it is done, names the failed ones on stderr and returns
exit code 5 when there were any. `--continue-on-error` reports per-file outcomes as JSON on stdout instead, and
`--skip-existing` continues an interrupted export. An unsafe output or asset
root or a collision between planned destinations stops the batch before per-file export
with exit code 6 and an error on stderr only.
See the [folder export command](../Sources/OfficeIMO.Tool/README.md#export-folders-with-a-report).

## Detect encryption without opening


`Detect` reports `IsEncrypted` when bounded content inspection finds encryption, without opening or decrypting the
file:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
ReaderDetectionResult detection = reader.Detect("quarterly.xlsx");
if (detection.IsEncrypted) {
    Console.WriteLine($"{detection.Kind} file is encrypted: {string.Join(", ", detection.Evidence)}");
}
```

It covers password-encrypted Office packages, legacy Word, Excel and PowerPoint files that mark themselves encrypted,
OpenDocument packages whose `META-INF/manifest.xml` declares encrypted entries, PDFs whose trailer has an encryption
dictionary, and ZIP archives with an encrypted entry. An `encryption:` evidence token names the signal. An encrypted
Office package stores its format inside the encrypted payload, so its `Kind` comes from a `.docx`, `.xlsx`, `.pptx` or
related extension. A PDF protected only by an owner password also reports `IsEncrypted` even though it opens without a
password.

`IsEncrypted = true` is a finding; `false` only means detection saw no encryption, not that the input is unencrypted.
Content is inspected in `PreferContent` mode, the standalone default, and in `ContentWhenUnknown` mode when the
extension is unknown; `ExtensionOnly` never inspects content. Reads use `ContentWhenUnknown` by default and also
check the first bytes of a file with a text extension, such as `.txt` or `.csv`: a Word document saved under that name
is read as Word and reported as `input-kind-mismatch`. A non-seekable stream, or `InspectContainers = false`,
limits a ZIP archive to its first entry and skips the OpenDocument manifest; a non-seekable PDF is checked only within
the probed prefix. Inspection also stops at `MaxProbeBytes` and `MaxContainerEntries`.

## Reuse an immutable read policy


`OfficeDocumentReaderBuilder.DefaultOptions(options)` captures common read and folder settings.
Registration and `Build()` each snapshot the policy, including nested budgets, encoding and folder
selection. Changing the original options, the builder or the copy returned by `reader.DefaultOptions`
does not reconfigure an existing reader.

Omitting per-read options uses that profile across path, stream, bytes, incremental, asynchronous,
folder and batch routes. An explicit `ReaderOptions` object replaces the complete common profile;
it does not merge individual fields. Explicit `ReaderFolderOptions` similarly replace folder defaults.
Standalone detection retains its own `ReaderDetectionOptions` contract, and `DetectKind` remains an
extension lookup that does not open a file.

## Operation budgets and decoding


`ReaderOptions.CreateSafeIngestion()` sets a 64 MiB input limit and finite aggregate budgets for chunks,
characters, blocks, assets and nested content. It also keeps the tight limits for uploaded files in the RTF, HTML,
Project, OpenDocument and Open XML readers, unless the handler's own options set them. Its values are a starting policy that applications can tighten:

```csharp
using OfficeIMO.Reader;

var options = ReaderOptions.CreateSafeIngestion();
options.ResourceLimits!.MaxChunks = 2_000;
options.ResourceLimits.MaxNestedInputBytes = 32L * 1024 * 1024;
options.ResourceLimits.MaxNestedDepth = 3;
options.ThrowOnInvalidTextBytes = true;
```

`ResourceLimits` is optional; unset budgets remain unlimited, except nesting, which stops at 64 levels. Limits span the root and its nested reads,
all files in one folder operation, and all workers in one batch. Exceeding them throws
`OfficeLimitExceededException` and ends the operation, including resilient folder and batch routes.
`MaxChunkCharacters` counts both `Text` and `Markdown`. Nested input budgets count decoded entries,
including intermediate archive payloads. Shared chunk/block objects and asset byte arrays count once.
Rich-model limits are checked when the engine returns its model; retain the owning format's parser,
archive, decompression and asset limits to control allocations inside that engine.

### Large archives

The archive handler extracts nothing to disk. It reads ZIP, 7z, RAR, TAR and ISO paths in place without copying them,
and reads CAB and MSI files into memory. It lists the archive first and decodes only the selected members: one at a time
for ZIP, TAR, ISO and single compressed files, and all selected members together for 7z, CAB, MSI and solid RAR groups.
A stream input is first copied into a private snapshot (in memory up to 64 MiB when the stream reports its length, otherwise a
private temporary file), so pass
a path for large archives. By default an archive above 512 MiB is refused before it is read, a member above 128 MiB is
skipped with a warning chunk, and once the selected members reach 512 MiB the read ends (a ZIP stops with a warning there instead,
and a nested archive is skipped). Each read also has a
cumulative operation budget (1 GiB input, 1 GiB selected, 2 GiB decoded, 4 GiB decompression work) that ends the read
with `OfficeLimitExceededException`. `ReaderOptions.MaxInputBytes` lowers the archive limit, so `CreateSafeIngestion()`
refuses archives above 64 MiB, and its `MaxNestedInputBytes` counts every decoded member. The
[archive handler guide](../Sources/OfficeIMO.Reader.Archives/README.md#large-archives) lists every limit, what happens at
each one and a worked 1 GB example in C# and PowerShell.

`LayoutTimeout` bounds the time one read spends laying out or rendering pages, such as Word page locations and DjVu
page images. It uses the same deadline as image export's `RenderTimeout`, so exceeding it throws
`OfficeImageExportTimeoutException`, a `TimeoutException`, while cancelling your own token still throws
`OperationCanceledException`:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddWordHandler(new ReaderWordOptions { IncludePageLocations = true })
    .Build();
var options = ReaderOptions.CreateSafeIngestion();
options.LayoutTimeout = TimeSpan.FromSeconds(30);
try {
    OfficeDocumentReadResult document = reader.ReadDocument("long-report.docx", options);
} catch (TimeoutException) {
    Console.WriteLine("Page layout took longer than 30 seconds.");
}
```

Routes that do not lay out pages ignore the limit. Batch and folder reads report a timed-out input with the `timeout`
code and continue.

`MaxChars` is a best-effort projection target. Atomic Markdown blocks and tables can exceed it with a warning;
Reader preserves their complete content. Use `ResourceLimits.MaxChunkCharacters` for a terminal operation limit.
Folder and detailed path reads run the same configured processors as single-document reads.

Text, source code, Markdown, CSV and subtitle handlers recognize UTF-8, UTF-16 and UTF-32 BOMs. Without a BOM they use
the supplied `TextEncoding`, or UTF-8. Text that is clearly not UTF-8 is read as UTF-16, windows-1250, windows-1251,
windows-1252 or Shift-JIS when one of them clearly fits, also in HTML that declares no encoding, and a warning names the
encoding and the setting that overrides it. Otherwise replacement decoding emits a warning; `ThrowOnInvalidTextBytes`
rejects malformed bytes. BOMs override `TextEncoding`. Other formats use their own codec policies. Chunk boundaries preserve Unicode surrogate pairs, and line breaks normalize to LF.

## Text and metadata projection


Supporting handlers can read text and metadata without building secondary Markdown, asset, visual,
form or OCR projections:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

var options = ReaderOptions.CreateSafeIngestion();
options.Projection = ReaderProjection.TextAndMetadata;
OfficeDocumentReadResult document = reader.ReadDocument("Policy.docx", options);
```

The default is `ReaderProjection.Full`. Check each handler's `SupportsTextAndMetadata` capability
and `TextAndMetadataExtensions` before requesting the lean projection. An empty extension list means
no extension restriction for a supporting handler; a nonempty list identifies its qualified subset.
Unsupported handlers and formats reject the request before parsing rather than silently running a full read.
Several legacy Office imports reconstruct pictures as part of loading and therefore remain Full-only.

The lean result retains text, source locations, metadata and configured native inspection evidence.
Its `CapabilitiesUsed` includes `officeimo.reader.projection.text-and-metadata`; an empty asset collection
in that profile means asset projection was not requested, rather than proving the source contains no images.
Options are snapshotted, and nested reads inherit the lean operation profile. Core does not reconstruct
unrequested Markdown when refreshing a text processor's changes.

This projection avoids secondary work; it is not a hard process-memory limit. Keep native parser,
package expansion and input limits alongside aggregate output budgets. Format owners document
any source structures that must still be decoded or validated during loading.

## Text projection


`ReaderProjection.Text` returns only text chunks. `GetText()` gives the same text as the
text-and-metadata projection, but the result carries no blocks, tables, pages, links,
assets, metadata, Markdown or nested results; it keeps the source, diagnostics and
`CapabilitiesUsed`, which includes `officeimo.reader.projection.text`:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

var options = ReaderOptions.CreateSafeIngestion();
options.Projection = ReaderProjection.Text;
string text = reader.ReadDocument("Policy.docx", options).GetText();
```

Every handler that supports the text-and-metadata projection supports this one, and the
same handlers reject it. A handler may read the text directly without building its
document model; otherwise Reader reduces the text-and-metadata result to one chunk per
text block, fallback chunk and table row that `GetText()` writes. Each chunk keeps its
source location, with its position in the text as `LogicalOrder`. The result has the
same shape either way. Nested reads inherit the text profile.

## Nested results and qualified capabilities


Archive, email and PDF attachment reads keep each delegated source's rich result in `NestedDocuments`, alongside the existing
flattened chunks. Each item supplies its virtual `Path` and complete `Document`, including available links,
forms, metadata, diagnostics and assets. Identifiers inside a child result remain local to that child.
Asset payload bytes stay in memory when requested and remain excluded from JSON transport.

The Reader source writes transport schema version 20 and reads versions 5 through 20. Check
`OfficeDocumentReadResultSchema.CurrentVersion` on the loaded library and call
`OfficeDocumentReadResultSchema.GetJsonSchema(result.SchemaVersion)` for the matching artifact.
Version 9 introduced recursive `nestedDocuments`. Version 10 introduced XPS/OpenXPS and explicit
`ReaderLocation.LogicalOrder`. Later versions added CHM (11), DjVu (12), DBF (13), Publisher (14),
TOML (15), comic book archives (16), FictionBook (17), Mobipocket (18), Access (19) and Project (20). An older schema can only
represent the input identities it defines.

Capability manifest version 7 includes incremental route flags, per-extension `FormatQualifications`, and lean-projection support.
A qualification records a format ID, extraction maturity, profile, preservation, limitations and evidence
references. Word, Excel and modern PowerPoint reuse their owner's format IDs. Other undeclared profiles
remain `Unqualified`; an available handler is not a claim of complete format preservation. Applications can
supply immutable `ReaderFormatQualification` values when registering a custom handler.

For model-specific token budgets, pass a `ReaderDelegateTokenCounter` to `ReaderHierarchicalChunkingOptions`:

```csharp
using OfficeIMO.Reader;

var tokenizer = new WhitespaceTokenizer();
var chunking = new ReaderHierarchicalChunkingOptions {
    MaxTokens = 800,
    TokenCounter = new ReaderDelegateTokenCounter("my-model:vocabulary-version", tokenizer.CountTokens)
};

// Stand-in for your model's tokenizer.
sealed class WhitespaceTokenizer {
    public int CountTokens(string text) => text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
}
```

The optional range callback counts the exact prefix-plus-source range without a temporary substring.
The application owns tokenizer dependencies and thread safety. The built-in counter estimates one token
per four UTF-16 characters; it does not represent a model vocabulary or guarantee a model token budget.

## Stable contracts


File reads retain the same source identity and timestamps through synchronous, asynchronous and batch
routes. Container result envelopes describe the outer input; member chunks retain their own provenance
through document processors. Folder byte limits charge the physical files accepted for parsing.
Native async file handlers are awaited directly. Synchronous file handlers run on a worker through the
reader's concurrency gate; their file-specific behavior also applies to async and batch reads.

Table exports accept cancellation while scanning and writing rows. Pass a token to
`tables.ExportTables(cancellationToken: token)` for CSV, Markdown and JSON together, or use
`table.ToCsv(token)`, `table.ToMarkdownTable(token)` and `table.ToJson(indented: true, cancellationToken: token)` separately.

- `ReaderOptions` and format-neutral input/processing limits
- `ReaderChunk` and the schema-versioned `OfficeDocumentReadResult`
- tables, pages, visuals, assets, links, forms, metadata, and diagnostics
- sync/async path, stream, byte-array, folder, and batch ingestion
- deterministic capability manifests with `OfficeIMO` versus `Custom` handler origins
- bounded nested-content delegation between configured handlers

Public namespaces remain `OfficeIMO.Reader`; the `.Core` name describes package and assembly ownership.
