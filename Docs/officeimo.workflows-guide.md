# OfficeIMO.Workflows guide

This guide covers the `OfficeIMO.Workflows` API beyond the [package README](../Sources/OfficeIMO.Workflows/README.md), which shows installation and a quick start.

## Apple iWork files

Every runner converts Pages to Word, Numbers to Excel, Keynote to PowerPoint and all three to PDF. `OfficeWorkflow.RegisterConversions()` adds the same routes to `OfficeConverter`. `IWorkWorkflowOptions`, in the `OfficeIMO.Workflows.IWork` namespace, holds the settings of one request.

```csharp
using OfficeIMO.Workflows;

var runner = new OfficeWorkflowRunner();
OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
    InputPath = "budget.numbers",
    OutputPath = "budget.xlsx",
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "numbers-xlsx"
});
```

`IWorkWorkflow.CreateRunner` takes read limits and an acceptance policy that apply to every iWork request of that runner, and runs the other routes and operations as well. An application that needs only the iWork conversions can use `IWorkWorkflow.CreateRunner(includeBuiltInRoutes: false)`. That runner rejects other routes and operations at validation, so a NativeAOT build compiles the iWork, Office and PDF owners without the remaining formats.

The runner captures the source, bounds input and output, reopens the staged destination through its format owner, verifies the source before publication, and applies the requested conflict policy. The `SourceSnapshot` diagnostic identifies captured bytes by SHA-256, length, selected filename, and `snapshotKind`. For a directory package, the checksum describes a deterministic private ZIP transport snapshot of the captured file membership and contents; it is not a checksum of an original ZIP file. `ConversionEvidence.Facts["packageContentSha256"]` separately identifies the normalized entries read by the iWork owner, including expanded nested indexes. It matches `IWorkDocument.ComputePackageContentHash()` for equivalent captured package content. Package-root replacement and changes to membership or content prevent publication. `ConversionEvidence` retains typed fidelity categories and compact producer, projection, and coverage facts after completed conversion, including when output validation or publication later fails or is cancelled. Successful publication does not establish complete source fidelity or visual equivalence. `OutputBytes` and `OutputSha256` describe the captured published artifact; result construction does not reopen the final path.

The default acceptance policy rejects explicitly partial editable reconstruction and previews without known full-document coverage. Pass `IWorkConversionOptions` to `CreateRunner` to choose editable or visual output, permit partial reconstruction, or normalize Numbers worksheet names. These options are copied when routes are registered. Each request can instead supply its own `IWorkWorkflowOptions`; the runner snapshots them before opening the source, so later caller edits cannot change a pending conversion. Destination renames, approximations, omissions, and unassessed source records remain reported.

```csharp
using OfficeIMO.Workflows;
using OfficeIMO.Workflows.IWork;

var settings = new IWorkWorkflowOptions();
settings.ConversionOptions.Mode = OfficeIMO.IWork.IWorkConversionMode.VisualOnly;
// Explicitly accept a preview that may cover only part of the source.
settings.ConversionOptions.RequireCompleteVisualCoverage = false;
var request = new OfficeWorkflowRequest {
    InputPath = "report.pages",
    OutputPath = "report.docx",
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "pages-docx",
    RouteOptions = settings
};
OfficeWorkflowResult preview = await runner.RunAsync(request);
```

The `pages-pdf`, `numbers-pdf`, and `keynote-pdf` routes compose the same editable adapters with the existing Word, Excel, and PowerPoint PDF owners. They reject visual previews, explicitly partial reconstruction, clipping, and unaccepted PDF-stage omissions before publication. The Numbers worksheet canvas carries native cell insets and includes every sheet, row, and column. Fitting table-only sheets can place multiple nonoverlapping grids on the same page. Other sheets retain worksheet pagination. Keynote includes hidden slides, and the notes-page layout includes speaker notes. To publish slide pages without notes, remove `PowerPointPdfContent.SpeakerNotes` from `KeynotePdfOptions.Content` and retain the reported omission. Font, layout, and rendering approximations remain in the result.

The [controlled Pages inline-table reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-inline-table-flow-word-v16.113.3.json) qualifies complete `pages-docx` and `pages-pdf` output for its fixed, unmerged grid. All values, borders and bold-cell selections survive; native Word and OfficeIMO PDF retain the source frame within the recorded raster tolerance. Pages DOCX reimport uses taller rows, and the portable PDF profile substitutes fonts. Floating tables, automatic sizing and other placement modes retain their existing acceptance limits.

```csharp
using OfficeIMO.Workflows;
using OfficeIMO.Workflows.IWork;

var pdfSettings = new IWorkWorkflowOptions();
pdfSettings.KeynotePdfOptions.PageLayout = OfficeIMO.PowerPoint.Pdf.PowerPointPdfPageLayout.NotesPages;
OfficeWorkflowResult pdf = await runner.RunAsync(new OfficeWorkflowRequest {
    InputPath = "presentation.key",
    OutputPath = "presentation.pdf",
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "keynote-pdf",
    RouteOptions = pdfSettings
});
```

Use `PagesPdfOptions`, `NumbersPdfOptions`, and `KeynotePdfOptions` for destination layout, font, and resource policy; request snapshots copy these options. Registered PDF options reject encryption before opening the source; apply the PDF protection workflow to a completed conversion. `ConversionEvidence` retains both the iWork and PDF reports, including serialization/font preflight evidence, with `conversionStages = iwork-editable,pdf`. `OfficeWorkflowRequest.ConversionOptions.CompressPdfOutput` applies the shared verified lossless PDF optimizer. Failed PDF saves and postprocessing retain available stage evidence and preserve an existing destination. Cancellation after staged-output reopening also removes staging without replacing the destination.

Supply a shared `OfficeRenderingProfile` when the source needs glyphs outside the PDF base fonts. This profile uses caller-owned font files and disables installed-font discovery:

```csharp
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows.IWork;

var fonts = new OfficeFontFaceCollection();
foreach (var (name, style) in new[] {
    ("Regular", OfficeFontStyle.Regular), ("Bold", OfficeFontStyle.Bold),
    ("Italic", OfficeFontStyle.Italic), ("BoldItalic", OfficeFontStyle.Bold | OfficeFontStyle.Italic)
}) fonts.Add("Carlito", File.ReadAllBytes($"fonts/Carlito-{name}.ttf"), OfficeFontFaceDescriptor.FromStyle(style));
fonts.Add("Noto Emoji", File.ReadAllBytes("fonts/NotoEmoji-VariableFont_wght.ttf"))
    .AddFallbackFamily("Noto Emoji");
fonts.Add("Noto JP Common", File.ReadAllBytes("fonts/NotoSansJP-OfficeIMO-Common.ttf"))
    .AddFallbackFamily("Noto JP Common");
fonts.AddFallbackFamily("Carlito");
var profile = new OfficeRenderingProfile("portable-iwork", fonts);
var portablePdfSettings = new IWorkWorkflowOptions();
portablePdfSettings.PagesPdfOptions.PdfOptions.RenderingProfile(profile);
portablePdfSettings.NumbersPdfOptions.PdfOptions.RenderingProfile(profile);
portablePdfSettings.KeynotePdfOptions.PdfOptions.RenderingProfile(profile);
portablePdfSettings.PagesPdfOptions.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();
portablePdfSettings.NumbersPdfOptions.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();
portablePdfSettings.KeynotePdfOptions.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();
```

Pass `portablePdfSettings` as `RouteOptions`. Choose licensed faces covering the characters and styles in the source; the profile does not bundle fonts in OfficeIMO. The [native-content PDF reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/iwork-composed-pdf-portable.json) pins these font inputs and licenses, text/value checks and every rendered page at its recorded source revision. Pages produces two pages and Keynote three. The recorded four-page Numbers output predates native inset handling. The current worksheet canvas uses effective Numbers cell insets when source row heights and column widths are enabled. Font substitutions, monochrome emoji, text metrics and numeric display remain approximations. Fitting, nonoverlapping, unrotated Numbers grids preserve their relative positions and physical row and column sizes on one page. Outside that profile, Numbers PDF follows the XLSX adapter’s table-per-worksheet layout and can split column ranges across pages. Native table titles and print scaling remain separate from grid placement.

The [mixed-font decimal-list reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-mixed-font-lists-v15.4.json) additionally qualifies complete one-page Pages conversion with three run families at a shared size, independent marker fonts, all nine decimal levels and native-edited insertion. Portable output declares standard-family substitutions; caller-supplied Arial, Times New Roman and Courier New faces retain the selected run styles. The fixture records all nine native/composed/receiving PDF pages and the font environment; broader typography and pagination remain separate qualification work.

The [composed PDF NativeAOT reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/iwork-composed-pdf-native-aot-macos-arm64-2026-10-11.json) qualifies the bounded Pages body/list and Keynote image profiles on macOS arm64 under .NET 10, with six caller-supplied portable fonts. It also checks a synthetic unpadded Numbers control, native Numbers padding rejection, other complete-content rejection policies, output limits and atomic cancellation. Run the existing `Build/Test-AotScenarios.ps1` gate with `-Scenario iwork-pdf-net8,iwork-pdf`. This qualification does not cover the complete workflow API, other architectures, sandbox hosts or Apple appearance equivalence. The .NET 8 host is configured, but its recorded Apple linker failure leaves native execution unqualified.

Routes accept local ZIP files, local directory packages, provider ZIP streams, and provider directory packages. Directory capture uses the bounded iWork container owner, including nested `Index.zip` packages. Output cannot be placed inside a source package or alias one of its members. For provider directories, set `InputDirectoryPackage` to an `OfficeWorkflowDirectoryPackageInput` containing the selected filename, a reopenable `OfficeWorkflowDirectoryInput`, and a permission-aware root identity/output-separation guard. Set an explicit `OutputPath` and omit `InputStream`. The shared runner captures at most `MaxEntries` members (10,000 by default) within `Limits.MaxInputBytes`, then invokes the format owner on private staging. Before publication it re-enumerates the original provider and verifies member identities and bytes. The provider guard must reject root replacement and destinations inside or containing the source package. Native sandbox/bookmark qualification remains separate from this provider contract. See the [iWork support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.iwork-support-matrix.md) for format limits.

Retained evidence includes identified source-unit totals and reconstructed, omitted, and unassessed counts. These totals describe units selected by the semantic projection, including explicitly omitted unsupported drawables and Numbers sheet references. Inactive templates, auxiliary table models/tiles, unresolved references, and unassessed content paths remain excluded. A visual preview does not establish individual object coverage. Full per-kind counts and native object identities are available on the owning adapter's `IWorkConversionReport`.

Conversion evidence includes source formula-expression and cache counts from `IWorkConversionReport.FormulaSummary`. These include separate unassessed expression and cache counts for supported headers declaring formulas in undecoded cells, independently of editable or preview output. Per-cell identities and assessments remain in the owning adapter report.

Declaration evidence retains `sourceDeclarationIssueCount` after destination disposal. It counts distinct selected paths with unreadable or rejected declarations, separately from reference occurrences and objects. Owner/path details and known outer field-value counts are available in `IWorkConversionReport.SourceDeclarationIssues`; unreadable nested content and preview coverage remain unassessed.

`cellFidelityIssueCount` counts selected cells with unresolved formatting, unsupported features, omitted comments or approximate numeric values. `omittedCellCommentCount` counts recovered comments omitted from editable PPTX tables. `approximateNumericCellCount` includes approximate formula caches. A cell with several flags contributes once to the first total.

Cell evidence retains `sourceCellIssueCount` after destination disposal. It counts materialized selected cells with decoding failures; native error markers and unmaterialized storage are excluded. Table identities, coordinates and messages are available in `IWorkConversionReport.SourceCellIssues`.

Reference evidence retains `sourceReferenceIssueCount`, `sourceMissingReferenceTargetCount`, `sourceMalformedReferenceCount`, `sourceRejectedReferenceSetCount` and `sourceUnexpectedReferenceTargetTypeCount` after destination disposal. These count failed declared occurrences in the core's assessed content paths, separately from identified objects. Repeated occurrences within a source field remain separate; reuse of a shared text or template archive does not multiply its evidence. Full owner identities, field paths and target identifiers remain in `IWorkConversionReport.SourceReferenceIssues`. Missing, unreadable or unsupported target-type references have unassessed fidelity; the counts do not establish omitted-object totals or preview coverage.

The [Pages inline-table reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-created-tables-v15.4.json) adds complete one-page PDFs for a created document and its Apple-saved numeric edit. Both retain all ten selected source units, two separate grids and Unicode/scalar text. The [inline-image reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-created-images-v15.4.json) adds created and Apple-resized PNG/JPEG bodies with all 12 selected units, point-sized frames and exact decoded colors/alpha. The pinned font profiles, independently decoded output and inspected rasters record the remaining locale, emoji, spacing and typography differences.

The [decimal-list reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-created-numbering-v15.4.json) adds a mixed body and its Apple-saved inserted parent. Complete one-page PDFs retain all ten selected source units, 14 original or 15 edited decimal markers, restarts, two levels, a table and an image. Native PDF exports supply independent expected counters. Font substitution, emoji appearance and exact native spacing remain recorded limits.

The [decimal marker-form reference](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/pages-decimal-marker-forms-v15.4.json) qualifies `(1)` and `1)` markers at levels 0–8 with uniform Arial 12 text. Each form retains all 37 original and 38 native-edited counters, starts/restarts and resumed scopes. Nine fixed-length text edits per form change only their declared UTF-8 ranges; further native text edits and a deepest-level insertion survive Pages 15.4 save/close/reopen. Native exports and strict saved OfficeIMO DOCX retain the marker forms and indents. Each preserved DOCX renders with all 154 native word bounds unchanged in Pages. All sixteen native/composed/receiving PDF pages are inspected; composed typography retains explicit font substitution. This is an OfficeIMO-authored, Apple-saved body profile, with no broader producer, font, container or pagination claim.

## Conversion routes and evidence

`IOfficeWorkflowRunner.ConversionRoutes` lists the routes a runner executes, and `OfficeWorkflowCatalog` describes every route and says which ones run without a registration.

Conversion engines outside this package plug in through `OfficeConverter.Register(IOfficeConversionRoute)`, the one public extension point for conversions. `OfficeWorkflowOperation.Convert` is the workflow step that runs those registered routes inside a workflow, with the publication guard, provider streams, directory packages and progress the runner adds; it is not a second way to register or implement a conversion. `OfficeWorkflowResult.ConversionEvidence` retains fidelity categories and compact source facts as `OfficeWorkflowConversionEvidence`; successful reopen does not establish visual equivalence.

Provider directory packages use `OfficeWorkflowRequest.InputDirectoryPackage` with a registered directory-package converter. The shared runner preserves member layout in bounded private staging and verifies original provider membership and content before publication. The host supplies permission-aware root identity and output-separation checks through `OfficeWorkflowDirectoryPackageInput.SourcePublicationGuard`. The selected filename determines routing; an explicit output is required.

## Saved conversion jobs


`OfficeBatchOptions` stores a local conversion batch as strict, versioned JSON.
The same definition runs in Studio's local-folder workbench, `OfficeIMO.Tool`,
and PSWriteOffice. Relative paths resolve against the job file's directory.
Loading or planning a job does not start a conversion.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

OfficeWorkflow.RegisterConversions();
var job = new OfficeBatchOptions {
    InputDirectory = "documents",
    OutputDirectory = "pdf",
    ResumeFrom = "conversion-state/plan.json",
    Extensions = [".txt", ".docx", ".html"],
    ConversionOptions = new OfficeConversionOptions {
        PlainTextPdf = new PdfTextImportOptions { EncodingName = "utf-8", TabSize = 4 }
    }
};
job.Save("monthly.officeimojob.json");
var saved = OfficeBatchOptions.Load("monthly.officeimojob.json");
var plan = await OfficeConverter.PlanAsync(saved);
if (plan.CanRun) {
    var result = await OfficeConverter.ConvertBatchAsync(saved);
    Console.WriteLine($"Completed {result.Summary.Completed}; failed {result.Summary.Failed}; skipped {result.Summary.Skipped}");
    if (result.Summary.FailureSummary is { } failure) Console.WriteLine($"Incomplete: {failure}"); // completed files remain
    else if (result.Summary.Canceled) Console.WriteLine("Cancelled before every input finished.");
}
```

Planning uses the batch executor's route selection, path policy and limits. It
reports selected and skipped inputs, proposed destinations, collisions and
configuration problems without creating output or checkpoint folders. Its item
sample is bounded; totals cover the discovery. A plan does not reserve paths,
verify visual fidelity or establish reusable checkpoint hashes. Execution checks
current sources and destinations again. Rename destinations are tentative.

A terminal discovery or file-budget error returns retained per-file counts and
`FailureSummary`. Check that field as well as `Canceled` and `Failed`: an aborted
run can retain a completed PDF without having an individually failed conversion.
Hosts report the terminal failure while keeping the completed artifacts available.

The `officeimo.conversion.job.v3` contract covers source selection, output and
checkpoint folders, route, profile, conflicts, budgets and portable conversion
choices: page ranges, PDF import modes, raster density, worksheet/HTML layout,
PDF compression, legacy import loss, supported strict-loss checks, and literal
text encoding/tab size. Capturing unsupported native renderer settings fails
explicitly. Provider handles, callbacks, custom font data and credentials are
outside this saved format. Direct typed workflow APIs retain their advanced
settings. Registered routes remain subject to the existing checkpoint limits.

`SourcePasswordEnvironmentVariable` and
`PdfPasswordEnvironmentVariable` contain names only. An executing host
supplies `OfficeBatchOptions.ResolveEnvironmentVariable`; planning
does not resolve secret values. Saving a request containing literal passwords
is rejected. Treat a job as an executable instruction: review its inputs,
destinations, replacement policy and referenced variables before running it.

Job files stay outside source, output and checkpoint trees. Saving requires an
existing parent directory and preserves an existing file unless replacement is
explicit. See the [three runnable job examples](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Workflows/Examples/ConversionJobs/README.md)
for folder conversion, a delivery document, and recovery from partial failure.

### Durable run reports

`OfficeConverter.ConvertAsync` records a loaded saved job's attempt when its
`ReportPath` is set, and finalizes it after the batch returns. The report parent
must exist, and reports stay outside source, output and checkpoint trees.

```csharp
string jobPath = Path.GetFullPath("monthly.officeimojob.json");
var saved = OfficeBatchOptions.Load(jobPath);
Directory.CreateDirectory("runs");
var recorded = await OfficeConverter.ConvertBatchAsync(saved with {
    ReportPath = Path.GetFullPath("runs/first.json")
});
Console.WriteLine(recorded.Summary.Completed);
if (recorded.RecordingError is { } recordingError) {
    Console.WriteLine($"The run report wasn't finalized: {recordingError}");
} else {
    var inspected = OfficeBatchReport.Load("runs/first.json");
}
```

The `officeimo.conversion.batch.v2` contract records run identity,
UTC timing, the admitted job file's SHA-256, output/checkpoint locations and a
bounded item list and complete `OfficeBatchSummary`. The batch report is shared with CLI JSON
and NDJSON presentation; item truncation is explicit. Runtime passwords,
resolvers and callbacks are excluded. An explicit retry is recorded separately
from the saved definition's fingerprint.

Readers distinguish a live writer from an abandoned attempt using its local
lease, never its age. Inspection does not open referenced files or grant reuse
authority. Checkpoints retain the source/output hash and publication contracts.
Initial recording failure prevents conversion; final recording failure is
returned through `RecordingError` alongside the retained batch result. Hosts
must report that failure without discarding completed output counts.

## Single conversions and file batches


`OfficeWorkflowRunner` executes its configured `ConversionRoutes`. `OfficeConverter` runs directory and selected-file batches after `OfficeWorkflow.RegisterConversions()`, with shared profiles, diagnostics and publication policies. Route-owned renderer settings use `OfficeConversionOptions.RouteOptions`. PDF export covers DOC, DOCX, TXT, XLSX, PPTX, HTML, Markdown, RTF, ODT/ODS/ODP, ODG/FODG, Visio, email (EML, MSG, OFT, TNEF), EPUB, Publisher PUB, XPS, OpenXPS, DjVu and CHM. CHM also exports linked Markdown and reflowable EPUB through its owning adapters. Other built-in targets include Markdown/HTML/RTF/ODT-to-DOCX, DOCX/XLSX/PPTX to ODT/ODS/ODP and back, PDF-to-DOCX/XLSX/PPTX/HTML and reviewed book-project-to-EPUB export. The executable set is the catalog's host route set (`OfficeConversionCapability.HostExecutable`), which the `officeimo convert` command and the `officeimo_convert` MCP tool also use.

Email PDF renders the styled message through the HTML-to-PDF engine: a header block with subject, sender, recipients and date, the HTML, RTF or plain body under the shared sanitization and remote-resource policy, inline MIME images, and a list of file attachments. `OfficeConversionOptions.EmailPdf` adjusts the header, attachment list, inline-resource limits and page settings. `OutputProfile = OfficeConversionProfile.TextOnly` selects the Reader text projection for archival output. EPUB PDF renders styled chapters and package images through the HTML-to-PDF engine in spine order, with a navigation outline and chapter-level findings. The same `TextOnly` profile selects EPUB’s Reader text projection. Unsupported or filtered files produce skipped outcomes; their count is separate from selected conversions.

Each EPUB chapter starts on a new page. Reflowable chapters use the print stylesheet, while fixed-layout chapters with a supported viewport use its page size. Page numbering continues across chapters. Publication-wide CSS `counter(pages)`, requested PDF parity padding and structured PDF headers or footers are reported as omissions.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

OfficeWorkflow.RegisterConversions();
var options = new OfficeConversionOptions {
    PlainTextPdf = new PdfTextImportOptions { TabSize = 4 }
};
OfficeConversionReport single = await OfficeConverter.ConvertAsync(
    "report.txt", "report.pdf", options, cancellationToken);
OfficeBatchReport batch = await OfficeConverter.ConvertBatchAsync(new OfficeBatchOptions {
    InputDirectory = "Documents", OutputDirectory = "PDF", MaxParallelism = 2,
    ConversionOptions = options
}, cancellationToken: cancellationToken);

var html = await OfficeConverter.ConvertBatchAsync(
    OfficeBatchOptions.ForFiles(new[] { "report.pdf", "appendix.pdf" }, "HTML", OfficeDocumentFormat.Html),
    cancellationToken: cancellationToken);
```

`Word`, `Excel`, `PowerPoint`, `Html`, `Markdown` and `PlainText` accept their owning adapter's typed options. `OfficeWorkflowRouteOptions` supplies RTF, Draw, Visio, XPS and other Tier 2 settings. A mixed batch selects the settings applicable to each route. Explicit renderer options take precedence over the cross-format `OutputProfile`. For ambiguous source extensions, use `RouteId = "html-pdf"` on single conversion options or `ConversionRouteId` on the batch; TXT otherwise remains literal text. Encrypted Office inputs use `ConversionOptions.SourcePassword`; PDF inputs use `PdfLoad.Password`. Passwords remain runtime inputs and are not stored in checkpoints. Receipts record only a slow derivation of the rendering settings, keyed by a random salt in the checkpoint manifest, so a checkpoint offers no cheap password check.

Draw conversion uses original page sizes and print-visible layers, including blank pages. `OfficeWorkflowRouteOptions.Draw` accepts the [owning converter settings](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.OpenDocument.Odg.Pdf/README.md). Its `ConversionEvidence` contains page-qualified source projection losses and PDF save-time diagnostics; successful publication does not mean lossless drawing fidelity. Set `OfficeConversionOptions.LossPolicy` to `Fail` to reject source and PDF-stage losses before publication. Rejections retain both stages' diagnostics and preserve existing destinations.

VSDX, VDX and VTX inputs select `visio-pdf` and produce one physical PDF page per source page, including blank pages. The route uses cached diagram geometry and printable layers by default. `OfficeWorkflowRouteOptions.Visio` accepts [VisioPdfExportOptions](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Visio.Pdf/README.md) with `Mode = VisioPdfProjectionMode.DiagramPages`; the direct adapter also offers a semantic report, which is outside the workflow's diagram-page contract. Legacy XML import, drawing projection and PDF serialization losses remain in `ConversionEvidence`. `LossPolicy = OfficeLossPolicy.Fail` rejects losses across all three stages before replacing a destination. Cached formula results and successful publication do not establish native Visio appearance or formula recalculation.

```csharp
using OfficeIMO;
using OfficeIMO.Visio.Pdf;
using OfficeIMO.Workflows;

OfficeWorkflow.RegisterConversions();
OfficeConversionReport diagram = await OfficeConverter.ConvertAsync("drawing.vdx", "drawing.pdf",
    new OfficeConversionOptions {
        RouteOptions = new OfficeWorkflowRouteOptions {
            Visio = new VisioPdfExportOptions { Mode = VisioPdfProjectionMode.DiagramPages }
        }
    });
```

`OfficeOperationLimits.MaxXmlCharactersInPart` bounds each XML part read by built-in DOCX, XLSX, PPTX, Draw and Visio conversions, including Office inputs normalized during PDF assembly. For VDX and VTX it bounds the complete XML source. Its default is 256 Mi characters. `OfficeBatchOptions` exposes the same setting per document; both APIs capture it before asynchronous source access.

Both `.xps` and `.oxps` select `xps-pdf`, using the native fixed-page reader and
PDF bridge. Single conversion, batches, PDF assembly and document preview share
that owner. Native logical structure is preserved strictly by default; unsupported
semantics fail before publication. The `Faithful` output profile is supported.
Assembly accepts native sources whose converted PDF has no semantic tags. The PDF
owner rejects merging tagged documents; it preserves the destination instead of
dropping native semantics. When semantic loss is acceptable, first convert with
the explicit opt-out below and assemble the resulting PDFs.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Xps;
using OfficeIMO.Workflows;

OfficeWorkflow.RegisterConversions();
OfficeConversionReport converted = await OfficeConverter.ConvertAsync("report.oxps", "report.pdf",
    new OfficeConversionOptions {
        RouteOptions = new OfficeWorkflowRouteOptions {
            Xps = new XpsPdfExportOptions {
                PdfOptions = { TaggedStructureMode = PdfTaggedStructureMode.None }
            }
        }
    }, cancellationToken);
```

The explicit semantic opt-out retains vector paint and markup-order Unicode.
`Xps.PdfCreateOptions` accepts the PDF engine's output settings, including encryption;
`CompressPdfOutput` uses the shared verified compression path. Native input limits
and workflow byte limits both apply. PDF serialization is bounded before the
runner reopens and publishes the artifact. See the [native preservation limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Xps/SUPPORT.md).

Ordinary batches support the existing `Fail`, `Rename` and `Replace` conflict policies. Directory discovery is incremental and skips filesystem links. Outputs retain the full relative source filename plus the target extension, so `report.doc` and `report.docx` have distinct PDF names. Explicit files retain relative paths when `InputDirectory` supplies their common root; otherwise they use their filenames, and destination collisions follow the selected policy.

## Web articles to EPUB

`WebArticleEpubCapture` turns an ordered set of HTTP(S) pages into an editable
`EpubPublication` with one chapter and a table-of-contents entry per article.
Each chapter includes its source link and any available byline, publication date
and site name. The result also exposes the extracted metadata, including
language and canonical URL, in chapter order.

```csharp
using OfficeIMO.Workflows;

var capture = await WebArticleEpubCapture.CaptureAsync(new[] {
    new WebArticleSource(new Uri("https://example.org/articles/harbour")),
    new WebArticleSource(new Uri("https://example.org/articles/orchard"))
}, new WebArticleEpubOptions { Title = "Weekend reading" });

using var publication = capture.Publication;
await publication.SaveAsync("reading.epub");
foreach (var diagnostic in capture.Report.Diagnostics)
    Console.WriteLine($"{diagnostic.Location} {diagnostic.Message}");
```

Supply `new WebArticleSource(finalUrl, savedHtml)` to use an existing HTML
snapshot. The final URL resolves relative links and images. Pages and images
use [Reader Web](../Sources/OfficeIMO.Reader.Web/README.md) for address, scheme, redirect,
timeout and response limits. The default transport blocks private addresses.
Set `Web.AllowedHosts` to restrict the sites and image hosts the capture can
contact. Query strings are omitted from source attribution and skipped-resource
locations by default. Set `Web.IncludeQueryInMetadata` to preserve them.

The extractor scores semantic containers and prose density, with a penalty for
link-heavy regions. It reads Open Graph, schema.org JSON-LD and HTML metadata as
data. Script-rendered articles, publisher styles and interactive media are
outside the static capture profile. Image collection recognizes common lazy
attributes and tries responsive candidates and their image fallback in order. Valid PNG, JPEG and
GIF images are embedded with names from alternative text, accessibility labels,
or a caption for a single-image figure. Explicitly decorative images can have
empty alternative text. The report lists omitted images that are tiny, blocked,
unavailable, unsupported or undescribed. Skipped images retain any available
description as prose. MathML equations produce an omission
diagnostic and keep any authored description. Email and telephone links remain
clickable in the EPUB.

One collection accepts 32 articles, with up to 8 MiB per HTML page and 16 MiB
of HTML in total. The HTML parser allows up to 100,000 nodes per source page
and 200,000 nodes in the assembled manuscript. Images are limited to 128 distinct
download attempts, 5 MiB per image, 32 MiB of image responses and 32 megapixels per image. A lower
`Web.MaxResponseBytes` applies to both pages and images. Resolved links and
image URLs are limited to 8,192 characters each. Resolved references and
expanded image and task names share a 2,097,152-character collection limit. An unreadable article
fails the collection. Use `capture.Report.ThrowIfLoss()` before saving when
omitted resources should stop publication. Customize the resulting cover and
reader output using the existing EPUB authoring and save APIs.

For file-based conversion, save the URLs as a UTF-8 `.webarticles` file with one
URL per line. Blank lines are ignored. Register the Workflows routes and convert
through `OfficeConverter` or select `web-articles-epub` in
`OfficeWorkflowRunner`.

```csharp
using OfficeIMO;
using OfficeIMO.Workflows;

OfficeWorkflow.RegisterConversions();
var report = await OfficeConverter.ConvertAsync("reading.webarticles", "reading.epub",
    new OfficeConversionOptions {
        RouteOptions = new OfficeWorkflowRouteOptions {
            WebArticleEpub = new WebArticleEpubOptions { Title = "Weekend reading" }
        }
    });
```

## PDF to EPUB

Convert a PDF to an EPUB with the same route in the workflow runner, CLI,
PowerShell, MCP and the Windows and Linux Studio conversion workbench.

```sh
officeimo convert source.pdf book.epub
officeimo convert source.pdf book.epub --epub-layout fixed-layout
```

Auto reflows pages with recoverable body text and preserves unresolved pages as
fixed-layout images in the same publication. The EPUB spine and page list follow
the selected source order, including repeated pages. The conversion report records
the layout for each occurrence and flags physical pages that may require OCR.
Explicit Reflowable mode requires body text on every selected page. Fixed Layout
renders each selected page as an image and keeps resolvable bookmarks. The image
pages preserve the visible page appearance. Reflow reconstructs selectable text
and retains resolvable local links.

Set layout and optional metadata through the route settings in .NET.

```csharp
using OfficeIMO;
using OfficeIMO.Workflows;

var runner = new OfficeWorkflowRunner();
OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "pdf-epub",
    InputPath = "source.pdf",
    OutputPath = "book.epub",
    ConversionOptions = new OfficeConversionOptions {
        RouteOptions = new OfficeWorkflowRouteOptions {
            PdfEpub = new PdfEpubOptions { Layout = PdfEpubLayout.Reflowable }
        }
    }
});

if (!result.Succeeded) throw new InvalidOperationException(result.Summary);
```

For scanned input, supply a configured `IOcrEngine` through
`PdfEpubOptions.OcrEngine`. Set `OcrLanguage` for the provider and `OcrPages` to
limit recognition to particular physical pages. `OcrDpi` sets the recognition
resolution (150 by default). The engine is invoked only on
selected pages that need OCR. The report records the mean confidence of accepted
words for each attempted page. Review OCR
text and layout before publication.

The CLI and MCP load the optional Tesseract provider assembly supplied by the
host. Keep its managed dependencies alongside it and install Tesseract plus the
trained data for the requested languages. [Tesseract provider setup](../Sources/OfficeIMO.Ocr.Tesseract/README.md#optional-provider-catalog)

```sh
officeimo convert source.pdf book.epub --ocr-language eng --ocr-pages 2,4-6 --ocr-provider-assembly ./providers/OfficeIMO.Ocr.Tesseract.dll
```

For MCP, start the server with `--ocr-provider-assembly` and pass `ocr: true`,
`ocrLanguage: "eng"` or `ocrPages: "2,4-6"` to `officeimo_convert`. Each option
enables OCR. `ocrPages` limits recognition and retains every source page in the book.

PSWriteOffice includes the provider adapter and discovers the installed Tesseract
runtime. Use `-Ocr` for its default language, or set `-OcrLanguage` explicitly.
`-Page` selects which source pages to publish. `-OcrPage` limits OCR within those pages.

```powershell
Convert-OfficeDocument -LiteralPath source.pdf -OutputPath book.epub -OcrLanguage eng -OcrPage '2,4-6'
```

For a PDF without bookmarks, the engine proposes chapter starts using level-one
headings, typography near page openings and patterns such as `Chapter II`.
Reflow omits detected running headers, footers and standalone edge page numbers.
It rejoins words across eligible line and page breaks. It removes explicit soft
hyphens and removes a visible hyphen when the joined spelling occurs elsewhere
in the source. It links same-page notes when a superscript number and a numbered
note have a unique match.

Assign `PdfEpubOptions.EditChapterPlan` to inspect the proposed chapter starts or
replace entries before the publication is written. Each entry identifies a
one-based occurrence in the selected page order and a one-based content block
within the prepared page. Fixed-layout pages keep their required spine boundaries.

```csharp
var options = new PdfEpubOptions {
    EditChapterPlan = plan => {
        if (plan.Count == 0) return;
        var opening = plan[0];
        plan[0] = new PdfEpubChapterStart(opening.PageOccurrence, opening.BlockNumber, "Introduction");
    }
};
```

The default limit is 500 selected page occurrences. Use a smaller page
selection or adjust the page limit and output budget for the workload.

## Book publishing


`BookManuscriptImporter` imports DOCX, Markdown, HTML, TXT, RTF and ODT into
reflowable EPUB, retaining each conversion stage's fidelity categories. TXT
detects UTF-8, UTF-16 and UTF-32 byte order marks and defaults to UTF-8. Invalid
byte sequences are replaced and reported. Blank lines and form feeds separate
paragraphs, wrapped lines are joined, and headings such as `Chapter IV`,
`Part 2` and `Epilogue` propose chapter breaks. RTF and ODT use their native
editable projections, including available title, author and heading styles. Word uses its static
final revision view: comments are omitted, fields use their stored visible results,
and live controls are outside the book contract. Notes and supported semantic content
remain in the publication. Markdown front matter supplies title, language and author.

For a one-step export, run `officeimo convert manuscript.docx book.epub` or
select EPUB in `officeimo_convert` or `Convert-OfficeDocument`. The catalog routes
use the source title metadata, then the first heading, then the source filename.
By default they start chapters at level-one headings and apply the Basic EPUB
typography. Set `OfficeWorkflowRouteOptions.EpubManuscript` to choose another
chapter level, typography profile or title in .NET.

```csharp
using OfficeIMO.Epub;
using OfficeIMO.Workflows;

var imported = await BookManuscriptImporter.LoadAsync("manuscript.md",
    new EpubManuscriptOptions { ChapterHeadingLevel = 1 });
BookProject project = BookProject.FromImport(imported);
imported.Report.ThrowIfLoss();
project.RenameChapter(0, "Opening chapter");
project.Stylesheet(EpubTypography.CreateStylesheet(EpubTypographyProfile.Prose));
await File.WriteAllBytesAsync("book.oibook", project.ToProjectBytes());
BookProject reopened = BookProject.LoadProject(await File.ReadAllBytesAsync("book.oibook"));
await File.WriteAllBytesAsync("book.epub", reopened.ToBytes());
```

Loading a file allows at most 64 MiB of manuscript input (`EpubManuscriptOptions.MaxInputBytes`
lowers it) and resolves assets only inside the manuscript's physical parent directory. It rejects
executable Word package parts. `LoadAsync(stream, sourceName, options)` reads a host-owned stream,
takes the format from the extension of `sourceName` and does not read files implicitly; a host may
supply a permission-aware `ResourceResolver` and set the base URI through `EpubManuscriptOptions.HtmlLoad`.
An already loaded `WordDocument` or `MarkdownDocument` converts with `ToEpubAsync(options)`.

`BookProject` owns validated edits: metadata, chapter insertion/removal/reordering,
chapter titles and XHTML bodies, resource renaming with reference repair, a project stylesheet, and cover selection.
`RenameResource(manifestId, containerPath)` delegates to the EPUB owner and retains the same undo/redo behavior as other project edits. Its resource-inspection limits are described in the EPUB README.

`SplitChapter(manifestId, boundaryId, newManifestId, newContainerPath, title)` delegates the atomic chapter split to the EPUB owner. The resulting content, navigation and reading-order changes participate in project undo/redo and persistence. See the EPUB README for supported boundaries and reference-repair limits.

`MergeChapters(firstManifestId, secondManifestId, boundaryId)` combines consecutive compatible chapters through the same owner and undoable transaction. Both navigation entries survive, and the second chapter's links target retained content or its new boundary. Pass `EpubChapterMergeOptions` to the overload to select body scopes, matter and language preservation, identifier repairs, stylesheet reconciliation or package refinement retargeting. The project delegates these choices to the EPUB owner and keeps the merge undoable. Unresolved conflicts fail without changing the project; see the EPUB README for the merge contract.
`ApplyContentEdits` accepts the EPUB owner's stale-checked element proposals and commits them as one undoable edit. Named revisions can capture the book before or after this transaction. See the EPUB README for element selection and batch validation.

`ApplyEdits` commits a complete editor draft atomically. Invalid or cancelled edits
retain the previous publication. Deleting a linked chapter requires repairing its
remaining links first. A blank creator retains the current creator. Package edits
have one bounded session-only undo/redo step. Named revisions are saved separately.
`PreviewChapter` renders through `OfficeIMO.Epub.Image` using retained package assets.
It selects the requested spine position and fails if that chapter was omitted by the
bounded reading policy. Navigation edits also reject incomplete reader projections,
retaining the complete publication when item, depth, or XML size limits are reached.

Capture editorial milestones explicitly with `CreateRevision(name)`. `Revisions`
returns immutable descriptors with an ID, name, UTC timestamp, SHA-256 hash and byte
count. `RestoreRevision(id)` restores publication content as an undoable edit;
`RemoveRevision(id)` removes only that snapshot. Import diagnostics and acceptance
remain project-wide. Direct edits through `Publication` are included when capturing
a revision, but are not automatically recorded as history.

```csharp
var baseline = project.CreateRevision("Before copyediting");
project.SetMetadata("Revised title", "en", "Author");
byte[] saved = project.ToProjectBytes();
var restored = BookProject.LoadProject(saved);
restored.RestoreRevision(baseline.Id);
restored.Undo(); // Return to the revised title.
```

Use `CompareRevision(id)` to compare a retained revision with the current book.
The EPUB owner reports metadata, reading-order, resource and source-text changes;
`TextChanges` contains bounded before/after excerpts. Comparison does not modify the
project, undo state or revision history. See the EPUB README for matching rules and
coverage limits.

A project retains up to 100 named revisions, with 128 MiB of combined stored EPUB
bytes and 256 MiB of combined expanded EPUB content. These limits are separate from
the current publication (up to 128 MiB). Capture and reopen reject an
exhausted bound without evicting existing revisions. Version-2 projects retain these
snapshots; version-1 projects remain readable. Session undo/redo is not persisted.
Revision hashes detect inconsistent stored content; they are not digital signatures.

The `.oibook` container stores `publication.epub`, named revision EPUBs and a versioned review record, with
physical ZIP validation and byte/count limits. Loading never extracts files.
Projects may retain non-fatal review findings until the author acknowledges them;
failure diagnostics cannot be accepted as export-ready. Every EPUB export still runs
the native writer's validation. Project review records are user-owned state, not an
authenticity certificate. Project instances are mutable and not thread-safe.
Hosts own destination permissions, conflict handling and safe publication; Studio
uses its existing verified storage owner for those operations.

## Batch book publication


The built-in `book-project-epub` route exports `.oibook` files through `BookProject`
and the EPUB writer. It uses the same runner, publication guards, conflict policies,
byte limits and checkpoint recovery as other conversions.

```csharp
OfficeWorkflow.RegisterConversions();
OfficeBatchReport published = await OfficeConverter.ConvertBatchAsync(new OfficeBatchOptions {
    InputDirectory = "BookProjects", OutputDirectory = "PublishedBooks", TargetExtension = ".epub",
    Extensions = [".oibook"], Recursive = true,
    MaxInputBytes = BookProject.MaxProjectBytes, MaxOutputBytes = 128L * 1024 * 1024,
    ResumeFrom = "PublishingState/plan.json"
}, cancellationToken: cancellationToken);
```

Outputs retain source names, such as `novel.oibook.epub`. Export requires saved author
acknowledgment of non-fatal import losses; failures always block it. The batch does
not acknowledge losses automatically. Accepted import findings and writer fidelity
findings remain structured workflow diagnostics. Only the current publication is
exported; named revisions and review records stay in the source project. Each staged
EPUB is reopened and checked by its owner before publication. This native check does
not replace EPUBCheck, accessibility review or independent-reader qualification.

For an individual in-memory project, `Save(path or stream, EpubSaveOptions, cancellationToken)`
and `ToBytes` apply explicit writer limits while enforcing the same import-review gate.

## EPUB to HTML and DOCX

Run `officeimo convert book.epub book.html` or
`Convert-OfficeDocument -Path ./book.epub -OutputPath ./book.docx`.
The same routes are available in the MCP `officeimo_convert` tool. HTML produces
one standalone document with chapters in spine order, linked notes, common
Dublin Core metadata and supported embedded raster images. DOCX keeps editable
chapter sections, headings, supported links and images, native note text and
supported document properties, with the EPUB identifier stored as a custom
property. Conversion reports identify layout, CSS, fonts
and other unrepresented content. Strict loss handling rejects an output when
the report records loss.

## Book delivery bundles


`ToDeliveryBytes` packages the current reviewed publication for a local handoff:

```csharp
byte[] delivery = project.ToDeliveryBytes(
    new EpubSaveOptions { ModifiedAt = new DateTimeOffset(2026, 10, 5, 12, 0, 0, TimeSpan.Zero) },
    cancellationToken: cancellationToken);
// The host owns destination permissions, conflict handling and safe file publication.
```

The ZIP contains exactly `publication.epub`, `package.opf` and `manifest.json`.
The OPF is copied byte-for-byte from the selected package in the exported EPUB,
including identifiers, refinements, extensions and the writer's modification time.
Its resource references remain relative to the original `PackagePath` recorded in
the manifest; the sidecar is for metadata inspection, not standalone rendering.

The version-1 `OfficeIMO.BookDelivery` JSON manifest records each payload's name,
media type, byte length and uppercase SHA-256, plus import acknowledgment and
separate import/writer diagnostics. Diagnostic loss categories are strings.
Diagnostics can include source locations and author-supplied text. Named revisions,
undo history and project review files are excluded. Hashes detect payload changes;
they do not authenticate the sender or protect a manifest that is replaced with
the payloads.

Delivery uses the same import-review and signature policies as `Export`. The native
writer check is recorded as `passed`; independent validation and retailer acceptance
are recorded as `not-performed`. The bundle performs no ONIX conversion, external
validation, upload or retailer-specific packaging.

The EPUB is limited to 128 MiB, its OPF sidecar to 4 MiB, and the manifest to 1 MiB
and 10,000 diagnostics per stage. `maxOutputBytes` can lower the 134 MiB delivery
ZIP ceiling. Writer limits remain effective and supplied options are not modified.
Exceeded bounds or cancellation return no bundle and leave the project intact.
Unchanged content and identical writer options produce identical delivery bytes
on the same runtime. The API returns bytes and does not write destination files.

## KDP offline delivery


`ToKdpDeliveryBytes` prepares a local handoff with a separate listing cover:

```csharp
byte[] handoff = project.ToKdpDeliveryBytes(
    File.ReadAllBytes("listing-cover.jpeg"),
    cancellationToken: cancellationToken);
```

Extract the ZIP before using KDP: upload `publication.epub` as the manuscript and
`listing-cover.jpeg` or `listing-cover.tiff` as the listing cover. The ZIP itself
is an OfficeIMO handoff format. `package.opf` and `manifest.json` are inspection
sidecars. The EPUB's embedded cover is preserved; this API does not replace it.

The API inspects the cover's actual format, dimensions and encoded color structure,
then decodes it using the existing managed Core decoder. It accepts supported
three-component JPEG and explicitly RGB single-page TIFF payloads with a display
width of 625–10,000 pixels and a display
height of 1,000–10,000 pixels after embedded orientation is applied. The manifest
records this dimension basis; cover bytes and orientation metadata are preserved.
Recommendations for larger images and a taller aspect ratio
remain recommendations. These checks follow the
[KDP listing-cover criteria](https://kdp.amazon.com/en_US/help/topic/G200645690).
The local encoded-size cap is 49,999,999 bytes, a conservative interpretation of
“less than 50MB”; the local decoding cap is 16 million pixels. These local limits
can reject images within the retailer's dimension limits. Unsupported decoder
profiles and multi-page TIFFs are rejected without converting the supplied cover.

The version-1 `OfficeIMO.KdpDelivery` manifest nests the ordinary delivery evidence
under `Delivery`, including exact payload hashes and import/writer diagnostics.
`Cover` records dimension and decode checks, local limits, recommendations and
`EncodedColorStructure` (`three-component-jpeg` or `rgb-tiff`). Grayscale and
four-component JPEGs, and TIFFs without one valid RGB photometric tag, are rejected.
The structural check and successful decode do **not** establish an RGB ICC profile
or validate all color-separation metadata. Those checks, visual orientation,
resolution, quality, matching the
listing and embedded cover, rights, commercial terms, accessibility assessment,
Kindle Previewer and retailer acceptance remain explicitly unchecked. Review
these separately; no overall retailer-ready status is emitted.
KDP recommends [Kindle Previewer](https://kdp.amazon.com/en_US/help/topic/G200634390)
before manuscript upload.

The API uses the ordinary export review/signature policies and preserves both
caller options and editorial history. It snapshots the cover and packages its
original bytes. The EPUB and OPF limits are unchanged, the combined manifest is
limited to 1 MiB, and `maxOutputBytes` can lower the 184 MiB ZIP ceiling.
No accounts are accessed, files written, images resampled or books uploaded.

## ONIX bibliographic export


ONIX calendar-date properties and `BookOnixUsageLimit.Date` use `DateTime` on all
supported targets. Only the year, month and day are used; time of day and
`DateTime.Kind` are ignored without time-zone conversion. Date intervals include
both calendar-day boundaries. For example, use `new DateTime(2026, 10, 5)`.

`ExportOnix` creates one ONIX 3.1 reference-tag product record for a single EPUB
digital download. It takes a selected title (the first by default) and an explicitly
selected ISBN-13 from the exported package. Supply the message identity, notification intent,
language, publisher and credits explicitly:

```csharp
// schemas is a compiled XmlSchemaSet loaded from vetted ONIX 3.1 reference XSD files.
var options = new BookOnixProductMetadata {
    SenderName = "Example Press", RecordReference = "digital-edition-42",
    SentAt = new DateTimeOffset(2026, 10, 5, 12, 0, 0, TimeSpan.Zero),
    Notification = BookOnixNotification.Confirmed,
    IdentifierId = "digital-isbn", LanguageCode = "eng", PublisherName = "Example Press",
    PublicationDate = new DateTime(2026, 10, 5),
    Contributors = [new("Alice Example", BookOnixContributorRole.Author),
                    new("Example Studio", BookOnixContributorRole.Illustrator, IsOrganization: true)]
};
BookOnixExportResult record = project.ExportOnix(options, schemas, cancellationToken: cancellationToken);
// record.Bytes is ONIX XML; record.PublicationBytes is the exact EPUB and record.PublicationReport its save report.
```

The selected `dc:identifier` must exist and contain a valid ISBN-13. The shared
ISBN validator checks spelling, prefix and checksum; it does not verify registration
or that an ISBN was allocated to this digital edition. Language codes use ONIX list
74 (`eng`, `pol`, `fre`), not BCP 47 tags. The supplied schema checks code membership.
Credits distinguish people from organizations and support author, editor,
translator, illustrator and other creative responsibility. Supply 1–100 credits,
or explicitly set `NoContributors = true` with an empty list. Missing EPUB credits
are not interpreted as an assertion that there are no contributors.

Early, advance and confirmed notifications are **complete-record replacements**.
Commercial and accessibility blocks are emitted only when supplied. This profile
has no series, subject, description or retailer-specific blocks.
Do not use it to update an existing richer trade record unless replacing that record
with this profile is intended. Subtitle and publication date are optional explicit
values; all other EPUB metadata stays in the EPUB and is not automatically mapped.
Block updates, deletion records and multi-product messages are outside this profile.

Add accessibility discovery information as explicit publisher assertions:

```csharp
record = project.ExportOnix(options with {
    Accessibility = new BookOnixAccessibilityMetadata {
        Summary = "Language-tagged text and labelled links; some diagrams lack extended descriptions.",
        Status = BookOnixAccessibilityStatus.Limited,
        Features = [BookOnixAccessibilityFeature.LanguageTagging,
                    BookOnixAccessibilityFeature.ClearLinkPurposes],
        AssessmentDate = new DateTime(2026, 10, 5),
        PublisherInformationUrl = "https://example.org/accessibility/edition-42",
        PublisherContactEmail = "accessibility@example.org"
    }
}, schemas);
```

These declarations use `ProductFormFeatureType` 09 and the supported
[ONIX list 196](https://ns.editeur.org/onix/en/196) values. Feature assertions describe
the edition as a whole. The typed API restricts supported code values; the ONIX
XSD checks their XML placement but does not enforce list 196 membership or verify
the truth of an assertion. A chapter-only TOC does not establish complete TOC navigation,
and partial narration does not establish synchronized audio for substantially all
text. EPUB metadata and validator passes never populate these fields automatically.

After an appropriate assessment, callers can explicitly supply
`Conformance = new(BookOnixWcagVersion.V2_2, BookOnixWcagLevel.AA)` to declare EPUB
Accessibility 1.1 plus that WCAG version and level. This is a publisher assertion,
not certification by OfficeIMO. Unknown accessibility cannot also assert conformance.
Legal exemption claims are outside this export profile.

Record certification provenance separately from conformance:

```csharp
var assessed = new BookOnixAccessibilityMetadata {
    Certification = new("Edition certifier", "https://certifier.example.org/scheme") {
        CredentiallingOrganizationName = "Credentialling organization",
        CredentiallingOrganizationUrl = "https://credentials.example.org/"
    },
    IndependentReportUrl = "https://certifier.example.org/reports/edition-1",
    IntermediaryInformationUrl = "https://intermediary.example.org/edition-1",
    CompatibilityReportUrl = "https://publisher.example.org/compatibility/edition-1",
    IntermediaryContactEmail = "accessibility@intermediary.example.org"
};
record = project.ExportOnix(options with { Accessibility = assessed }, schemas);
```

`Certification` requires a certifier name and organization or scheme URL (90/93);
its optional credentialling organization uses 88/89. Product-specific independent
reports use 94, trusted intermediary information uses 95, publisher information uses
96, compatibility testing reports use 97, and intermediary contacts use 98. A report
can describe an assessment without certification, so report URLs do not require a
certifier. Neither certification provenance nor reports add a conformance declaration.
The example uses fictional organizations; supply only claims supported by the actual
edition's assessment.

Omit `Accessibility` when no assertions are supplied; an empty declaration is rejected.
Feature lists must be distinct and contain at most 32 supported values. Text fields
are limited to 4096 characters, URLs must be absolute HTTP(S) without credentials,
and contacts must be plain email addresses. Export does not fetch URLs, send email,
verify assessments or derive an assessment date from the transmission timestamp.

Add explicit commercial metadata when the record must describe a market offer:

```csharp
var uk = new BookOnixTerritory { Countries = ["GB"] };
record = project.ExportOnix(options with {
    Commercial = new BookOnixCommercialMetadata {
        PublishingStatus = BookOnixPublishingStatus.Active,
        SalesRights = [new(BookOnixSalesRightsKind.Exclusive, uk)],
        Supplies = [new() {
            Territory = uk, SupplierName = "Example Press",
            SupplierRole = BookOnixSupplierRole.PublisherToCustomers,
            Availability = BookOnixAvailability.Available,
            Prices = [new() { Kind = BookOnixPriceKind.RecommendedIncludingTax,
                             Amount = 9.99m, CurrencyCode = "GBP" }]
        }]
    }
}, schemas, cancellationToken: cancellationToken);
```

Territories use explicit `Countries` and/or `Regions`, or `Worldwide = true` with
optional `ExcludedCountries` and `ExcludedRegions`. Country codes are uppercase
ONIX list 91 values and the supplied schema checks membership. Regions use a bounded
[ONIX list 49](https://ns.editeur.org/onix/en/49) geographic profile: Australian
states/territories, Belgian regions, Canadian provinces/territories, mainland Chinese
alphabetic subdivision codes, `ES-CN`, `FR-H`, `GB-ENG`, `GB-NIR`, `GB-SCT`, `GB-WLS`,
and US states plus `US-DC`. Deprecated aliases, airport markets, economic aggregates
and other region hierarchies are rejected. Each list accepts at most 250 unique codes.

```csharp
var california = new BookOnixTerritory { Regions = ["US-CA"] };
var restOfUs = new BookOnixTerritory {
    Countries = ["US"], ExcludedRegions = ["US-CA"]
};
```

An included region cannot repeat its included parent country. An excluded region
must belong to an included country or the worldwide scope; its parent cannot also
be excluded. Rights territories cannot overlap in this profile. Available,
forthcoming or temporarily unavailable supply must fit the union of declared
for-sale rights. A finite subdivision list never implies a whole-country grant,
and no finite country list is treated as worldwide permission. A country grant
excluding California and a separate California grant can jointly cover the US.
Unavailable or withdrawn supply can be reported after rights are lost. Undeclared
territories remain unstated, and OfficeIMO does not verify rights ownership.
Regional territories also apply to collateral text and supporting resources;
recipient interpretation remains a separate qualification step.

Each supply requires prices or an explicit `Unpriced` reason: `Free`,
`ToBeAnnounced` or `ContactSupplier`. A zero price does not mean free. Prices preserve
positive decimal amounts without rounding or currency conversion and distinguish
recommended, fixed, supplier-net and publisher agency price bases and tax inclusion.
Currency codes use ONIX list 96. Price territories default to the declared supply
market and may narrow it; they cannot broaden it. Optional `ValidFrom` and `ValidUntil`
dates preserve the supplied effective period and reject a reversed interval.
Overlapping-offer resolution is not supported by this profile.
Jurisdiction-specific business rules are not calculated or qualified.

Forthcoming publishing status requires `PublicationDate`; cancelled or indefinitely
postponed status forbids it. Supplier availability has its own date: not-yet-available
or temporarily unavailable supply requires `ExpectedSupplyDate`, or the explicit
`ExpectedSupplyDateUnknown` exception when no date is known. Other availability states
do not accept that expected-date declaration. Product publishing status and supplier
availability are separate assertions.

Use `BookOnixPrice.Discounts` for up to 16 explicit business-to-business discount
declarations. The containing price's amount, currency, territory and effective dates
remain unchanged:

```csharp
var price = new BookOnixPrice {
    Kind = BookOnixPriceKind.RecommendedExcludingTax,
    Amount = 10.00m,
    CurrencyCode = "GBP",
    Discounts = [
        new() { Kind = BookOnixDiscountKind.Rising, MinimumQuantity = 1,
            MaximumQuantity = 9, Percent = 10.00m },
        new() { Kind = BookOnixDiscountKind.Rising, MinimumQuantity = 10,
            Percent = 20.00m }
    ]
};
```

Discount kinds follow [ONIX list 170](https://ns.editeur.org/onix/en/170). Each
needs a percentage from 0–100, a nonnegative amount per copy no greater than the
price, or both. Decimal scale is preserved. Optional copy quantities must be positive
integers; a maximum requires a minimum and cannot precede it. Omitting quantities
leaves them unspecified. An empty list makes no discount assertion; an explicit zero
is retained. A zero percentage cannot accompany a positive amount.

The exporter preserves declaration order. It does not resolve overlapping tiers,
select a discount, stack declarations, check percentage/amount arithmetic, calculate
net prices or recalculate taxes. Cumulative periods and purchaser eligibility remain
trading-partner agreements; price effective dates are not a cumulative-order period.

For trading-partner codes, use `BookOnixPrice.DiscountCodes`:

```csharp
var codedPrice = new BookOnixPrice {
    Kind = BookOnixPriceKind.RecommendedExcludingTax,
    Amount = 10.00m,
    CurrencyCode = "GBP",
    DiscountCodes = [new() {
        Scheme = BookOnixDiscountScheme.ProprietaryDiscount,
        SchemeName = "Example Press trade terms",
        Code = "A1"
    }]
};
```

The seven schemes follow [ONIX list 100](https://ns.editeur.org/onix/en/100).
Proprietary discount and commission schemes require a distinctive `SchemeName`;
other schemes omit it. Up to 16 codes are retained in supplied order, before numeric
discounts. Codes and scheme names use the existing 4096-character text limit.
BIC codes require five ASCII letters followed by one to three alphanumeric
characters. ISNI-based codes require 15 digits and a final digit or `X`, followed
by a hyphen and one to three alphanumeric characters. Input is preserved verbatim.
These checks do not verify ISNI checksums or allocation, BIC prefix ownership,
local terms-code membership, partner eligibility, or code-to-rate mappings.
Discount and commission codes keep their distinct scheme values; neither changes
the price or creates a numeric discount automatically.

Tax-inclusive prices can carry up to 16 explicit `BookOnixTax` components:

```csharp
var price = new BookOnixPrice {
    Kind = BookOnixPriceKind.RecommendedIncludingTax,
    Amount = 10.50m,
    CurrencyCode = "PLN",
    Taxes = [new() {
        Type = BookOnixTaxType.ValueAdded,
        RateCode = BookOnixTaxRateCode.Lower,
        RatePercent = 5.00m,
        TaxableAmount = 10.00m,
        Amount = 0.50m
    }]
};
```

These are illustrative publisher-supplied values, not a tax-rate recommendation.
Types follow [ONIX list 171](https://ns.editeur.org/onix/en/171); optional rate
classifications follow [list 62](https://ns.editeur.org/onix/en/62). Each component
needs a percentage, a tax amount, or both, and can describe the affected price part.
Values retain decimal scale and use the price's currency and territory. Percentages
are bounded to 0–100, taxable amounts must be positive, and tax amounts cannot be
negative. Each supplied taxable amount plus its tax must fit within the price;
the sum of supplied tax amounts cannot exceed it. Zero-rate assertions cannot carry
positive tax amounts. Different taxes may share a taxable base, so taxable bases
are not summed.

Use `TaxExempt = true` with an empty `Taxes` list to assert exemption. A zero-rated
tax uses `BookOnixTaxRateCode.Zero`; an empty list alone leaves tax information
unstated. Tax components require a tax-inclusive price kind. OfficeIMO does not
calculate missing values, reconcile percentage arithmetic or rounding, determine
applicable laws, or verify that a rate classification applies to the market.

Commercial metadata is bounded to 32 rights declarations, 32 supplies, 16 prices per
supply and 250 unique codes per country list. The total XML byte limit still applies.

The host supplies and owns the provenance of a compiled `XmlSchemaSet` declaring
`ONIXMessage` in `http://ns.editeur.org/onix/3.1/reference`. OfficeIMO ships no ONIX
schema files and fetches none during export. The [opt-in evidence runner](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/Epub/README.md#onix-fixtures)
shows loading with a resolver restricted to three local schema files. The exporter
enforces that schema and rejects validation findings; schema validation alone does
not establish business-rule completeness or recipient acceptance.

The same import-review and EPUB signature gates apply as for `Export`. Results retain
import findings, acknowledgment, writer findings and an EPUB SHA-256 captured at
export time. They perform no upload or independent EPUB validation. Options do not
change project metadata or history. Text fields are limited to 4,096 characters,
the inspected OPF to 4 MiB and ONIX XML to 1 MiB. EPUB writer limits and signature
policy can be supplied separately through `epubOptions`. Project instances, input
credit/commercial lists and schema sets must not be mutated concurrently with export.

### Title selection and subjects

`TitleId` selects a `dc:title` by its OPF identifier from the exact exported EPUB.
Omitting it retains the first-title default. Missing identifiers are rejected;
selection does not change EPUB metadata. `Subtitle` remains an explicit assertion.

`AlternativeTitles` adds up to 32 publisher-supplied product-level titles after the
selected distinctive title. Declare their meaning explicitly: original-language,
abbreviated, parallel-language, former, distributor, cover, back-cover, expanded,
widely known alternative, spine, or intermediate translation title. Serial-only
title types are outside this book profile. Multiple titles of the same type are
allowed, for example parallel titles in different languages; caller order is retained.

```csharp
var translated = existingOptions with {
    AlternativeTitles = [
        new() { Type = BookOnixAlternativeTitleType.OriginalLanguage,
            Title = "L’histoire", LanguageCode = "fre", TitleSorting = new() { Prefix = "L’" } },
        new() { Type = BookOnixAlternativeTitleType.OtherLanguage,
            Title = "Historia", LanguageCode = "pol" }
    ]
};
```

Each alternative may carry a subtitle and an ONIX list 74 language code, applied to
its title, sorting components and subtitle. Omitted language remains unspecified.
These are separate ONIX assertions: they neither change EPUB metadata nor infer
translation history or territorial applicability. The supplied schema validates
codes, while retailer acceptance requires recipient-specific qualification.

`TitleSorting` distinguishes an unknown prefix from a publisher's explicit sorting
instruction. It is available on `BookOnixProductMetadata`, a simple `BookOnixCollection`,
`BookOnixAlternativeTitle`, and each `BookOnixCollectionTitleElement`:

```csharp
var prefixed = existingOptions with {
    // For a selected EPUB title such as "The history of publishing":
    TitleSorting = new() { Prefix = "The " }
};
var unprefixed = existingOptions with { TitleSorting = new() };
```

Omitting `TitleSorting` retains the unsplit `TitleText` output. `new()` asserts
`NoPrefix` and writes the full title as `TitleWithoutPrefix`. Supplying `Prefix`
writes it as `TitlePrefix` and removes that exact leading text from
`TitleWithoutPrefix`. Include any separator to remove in the prefix, such as the
space in `"The "`. Matching is ordinal and case-sensitive; text, punctuation and
remaining whitespace are preserved. Prefix plus remainder reconstructs the full
title exactly. Empty, whitespace-only, mismatched and exhaustive prefixes are
rejected. OfficeIMO does not infer sorting rules from language or strip articles
automatically.

`BookOnixProductMetadata.TitleSorting` applies to the selected title from the exported
EPUB. Alternative titles use their own declared text and language. For collections,
the declared title language applies to both prefix and remainder.
Sorting cannot be attached to a part-only element. With `TitleElements`, place
sorting on each element, not on the collection's simple-title fields. The choice
is explicit because `TitleText` is deprecated but still accepted in ONIX 3.1;
existing callers retain their output until they supply a sorting assertion.

Declare discoverability metadata in `Subjects`:

```csharp
var options = existingOptions with {
    TitleId = "catalog-title",
    Subjects = [
        new() { Scheme = BookOnixSubjectScheme.Bisac, Code = "JUV000000", IsMain = true },
        new() { Scheme = BookOnixSubjectScheme.Thema, Code = "YFB", IsMain = true,
            SchemeVersion = "1.5",
            Headings = [new("Children's fiction", "eng"), new("Literatura dziecięca", "pol")] },
        new() { Scheme = BookOnixSubjectScheme.Keywords,
            Headings = [new("stories; adventure", "eng")] }
    ]
};
```

The supported [ONIX list 27](https://ns.editeur.org/onix/en/27) schemes are Dewey,
Library of Congress classification and headings, BISAC, keywords, named proprietary
schemes, Thema categories and its six qualifier schemes. Each declaration needs a
code or heading; keywords use heading text only. Use semicolon-separated keywords
in one heading per language. Proprietary schemes require `SchemeName`; standard
schemes omit it. Optional versions are preserved verbatim.

Export accepts up to 64 subjects with 16 headings each. A subject cannot repeat a
heading language. A single heading may omit its language; repeated headings require
a distinct explicit language on every entry. Heading language codes use ONIX
list 74 rather than EPUB BCP 47 tags. At most one subject per scheme (and name for
proprietary schemes) can be main; keywords and Thema qualifiers cannot be main.
Text fields use the existing 4096-character bound and the total XML limit still
applies. Subject authority strings in the EPUB are not automatically mapped. Schema
validation checks ONIX structure and list values, not membership of individual
subject codes, supplied scheme versions, classification suitability or discoverability
in a recipient's catalog.

### Collateral text and attribution

`CollateralTexts` carries publisher-supplied descriptions, review quotes, excerpts,
cover copy and other supporting text. The recipient of this copy is separate from
the readership of the book:

```csharp
var options = existingOptions with {
    CollateralTexts = [new() {
        Type = BookOnixTextType.ReviewQuote,
        Audiences = [BookOnixContentAudience.EndCustomers],
        Texts = [new("A supplied review quotation.", "eng")],
        Authors = ["Example Reviewer"],
        SourceCorporate = "Example Journal",
        SourceTitles = [new("Review of the book", "eng")],
        SourceLinks = ["https://example.org/review"],
        PublishedOn = new DateTime(2026, 9, 1),
        UsableFrom = new DateTime(2026, 10, 1)
    }]
};
```

The profile supports [ONIX list 153](https://ns.editeur.org/onix/en/153) text types
02–19: short/full product descriptions, table of contents, cover copy, current or
previous-edition/work review quotes, endorsement, headline, feature, biographical
note for all contributors, publisher notice, excerpt, index, short/full collection
descriptions, new feature and version history. Each item requires explicit
[list 154 recipients](https://ns.editeur.org/onix/en/154). Recipient codes must be
distinct; `Unrestricted` cannot accompany another code. List order becomes the
collateral sequence order.

Text defaults to plain text (`textformat="06"`). Markup-like input remains
literal unless the variant explicitly selects `Format = BookOnixCollateralTextFormat.Xhtml`;
links are never fetched. Each item supports up to 16 language variants,
16 authors, 16 source-title variants and 16 source links. Language codes use ONIX
list 74. Each repeated text or source-title list requires distinct explicit languages
on every entry; a single value may omit its language. Source
links require absolute HTTP(S) URLs without credentials. Optional `Territory`
reuses the existing country/worldwide profile and describes use of the collateral,
independently of product sales rights.

There may be at most 64 items. Each text variant accepts up to 65,536 UTF-16 code
units, and texts, source titles, rating units, license names, license expression links, supporting-resource notes, filenames and links share
a 524,288-unit export budget. Source
titles and other attribution fields retain the 4096-unit field bound. Short product
and collection descriptions additionally permit at most 350 Unicode scalar values,
so a supplementary character counts once. The complete ONIX document still has its
1 MiB serialized size limit.

`PublishedOn` and `UpdatedOn` describe the collateral. `UsableFrom` and `UsableUntil`
carry its permitted-use dates; reversed intervals are rejected. These dates,
restricted-recipient labels and territory declarations are metadata assertions,
not access controls: export includes the text and does not enforce embargoes or
filter a recipient's copy. The publisher remains responsible for accurate attribution,
permission to use the text and recipient acceptance. Use `SupportingResources` for separately hosted media and files. No text or
attribution is inferred from EPUB content, and export does not change the book.

#### Review ratings

Attach a publisher-supplied score to `ReviewQuote`, `PreviousEditionReview` or
`PreviousWorkReview` text with `ReviewRating`:

```csharp
var review = new BookOnixCollateralText {
    Type = BookOnixTextType.ReviewQuote,
    Audiences = [BookOnixContentAudience.EndCustomers],
    Texts = [new("A supplied review quotation.", "eng")],
    ReviewRating = new(4.5m, Limit: 5) {
        Units = [new("stars", "eng"), new("gwiazdki", "pol")]
    },
    SourceCorporate = "Example Journal"
};
```

The decimal score must be nonnegative. An optional `Limit` must be a positive
integer at least as large as the score. Missing limits and units stay absent;
export does not assume a five-star scale or convert between scales. Numeric
output uses an invariant decimal point and retains decimal precision.

Up to 16 plain-text unit translations are supported, each at most 50 UTF-16 code
units. Repeated units require distinct explicit ONIX list 74 languages; a single
unit may omit its language. Units share the collateral text budget. Ratings may
accompany plain text or XHTML review variants, but not descriptions or endorsements.
The publisher supplies and verifies the score, source and permission to quote it;
OfficeIMO does not fetch reviews, calculate aggregates or validate a reviewer's judgment.

#### Supporting resources

Set `SupportingResources` on `BookOnixProductMetadata` to describe publisher-supplied
cover images, contributor recordings, trailers, samples and promotional files.
Resources may accompany collateral text or appear on their own:

```csharp
var cover = new BookOnixSupportingResource {
    Type = BookOnixResourceContentType.FrontCover,
    Mode = BookOnixResourceMode.Image,
    Audiences = [BookOnixContentAudience.EndCustomers],
    Credits = [new("Publisher and cover artist", "eng")],
    AlternativeTexts = [new("A blue cover with the title in white", "eng")],
    Versions = [new() {
        Form = BookOnixResourceForm.Downloadable,
        FileFormatCode = "D502", // ONIX JPEG code
        ImageWidth = 1200,
        ImageHeight = 1800,
        FileName = "cover.jpg",
        Links = [new("https://example.org/cover.jpg")],
        UpdatedOn = new DateTime(2026, 10, 6)
    }]
};
var resourceOptions = options with { SupportingResources = [cover] };
```

The profile supports 55 current [list 158 content types](https://ns.editeur.org/onix/en/158),
excluding transitional thumbnail code 27 and deprecated codes 53 and 99. Use
`FrontCover` for a thumbnail version of a current cover. All six
[list 159 modes](https://ns.editeur.org/onix/en/159) and three
[list 161 forms](https://ns.editeur.org/onix/en/161) are explicit. `Linkable`
describes sender-hosted content, `Downloadable` describes a copy the recipient
hosts, and `EmbeddableApplication` describes an application supplied for embedding.
Export performs none of those operations.

Each export accepts up to 64 resources, with one to 16 versions per resource and
one to 16 distinct URL/language pairs per version. Links must be absolute HTTP(S)
URLs without credentials and use the existing 4096-character field bound.
Alternate URLs may share a language or all omit it. When language tags differ,
every link must carry an explicit ONIX list 74 language; mixing tagged and untagged
links is rejected. Links are preserved without fetching them.

`Credits`, `Captions`, `CopyrightHolders` and `AlternativeTexts` accept up to 16
plain-text translations each, at most 4096 UTF-16 code units per note. Repeated
notes require distinct explicit languages. These properties reuse
`BookOnixCollateralTextValue`; XHTML notes are outside this profile. Audio and
video resources may declare a nonnegative whole-number `LengthMinutes` estimate.

`BookOnixContributor.Identifiers` accepts up to 16 identifiers, one per type and
proprietary scheme name, on product and collection credits. `Isni` and `Orcid`
use compact ONIX values: 15 ASCII digits followed by a digit or uppercase `X`,
without spaces, hyphens or a URL prefix. Checksums, registration and ownership
are not verified. `Proprietary` requires a distinctive `SchemeName`; both the
name and value are limited to 100 UTF-16 code units.

A resource's `ContributorReferences` accepts up to 16 distinct identifiers and
emits [list 160 features 05, 06 and 11](https://ns.editeur.org/onix/en/160).
Every reference must match an exported product contributor; collection-only
credits do not qualify. The same identity may appear in multiple product roles.
Proprietary values reused across different scheme names are rejected when
referenced, because the resource feature cannot retain the scheme name.
Reference values share the aggregate collateral text budget.

```csharp
var personId = new BookOnixContributorIdentifier(
    BookOnixContributorIdentifierType.Proprietary, "writer-42", "Example Press people");
var portraitOptions = options with {
    Contributors = [new("Alex Writer", BookOnixContributorRole.Author) {
        Identifiers = [personId]
    }],
    SupportingResources = [cover with { ContributorReferences = [personId] }]
};
```

Each version can declare a [list 178 format code](https://ns.editeur.org/onix/en/178),
positive image dimensions, a filename of at most 255 UTF-16 code units, a
nonnegative exact `ByteLength`, and a 64-hex-digit `Sha256`. Format, mode, URL and
file details are supplied separately; export does not infer them, download the
asset, calculate its digest or verify its contents. Filenames cannot be paths.
Resource notes, links, filenames and license text share the existing aggregate
collateral budget. The complete ONIX document retains its size limit.

Versions reuse `UsageConstraints` and `Licenses`, with the same validation and
schema qualification limits as collateral text. `UsableFrom`, `UsableUntil` and
`UpdatedOn` describe that version's dates; reversed usage intervals are rejected.
The optional resource `Territory` and recipient declarations describe permitted
use without controlling access. Resource and text sequences are emitted in their
respective supplied order.

Resource metadata does not insert assets into the EPUB or change its bytes.
Alternative text and rights declarations remain publisher assertions, not proof
of accessibility or permission. Contributor identity links, image background and
perspective features, XHTML feature notes, and additional version features such
as previous-filename instructions are outside this profile. Recipient download,
rendering and acceptance require separate qualification.

#### Collateral usage constraints

`UsageConstraints` describes permitted, limited or prohibited uses of a collateral
item. For example, a publisher can supply a copying allowance and a separate
text-and-data-mining prohibition:

```csharp
var excerpt = new BookOnixCollateralText {
    Type = BookOnixTextType.Excerpt,
    Audiences = [BookOnixContentAudience.EndCustomers],
    Texts = [new("An excerpt supplied by the publisher.")],
    UsageConstraints = [
        new(BookOnixUsageType.CopyPaste, BookOnixUsageStatus.Limited) {
            Limits = [BookOnixUsageLimit.Number(BookOnixUsageUnit.Words, 250)]
        },
        new(BookOnixUsageType.TextAndDataMining, BookOnixUsageStatus.Prohibited)
    ]
};
```

The profile supports the current [list 145 usage types](https://ns.editeur.org/onix/en/145),
[list 146 statuses](https://ns.editeur.org/onix/en/146) and
[list 147 units](https://ns.editeur.org/onix/en/147). Each item accepts up to 32
constraints, each with up to 32 distinct units. Repeated usage types can describe
separate dated periods; export does not resolve overlapping assertions or select
an applicable period.

Use `BookOnixUsageLimit.Number(unit, quantity)` for nonnegative numeric limits.
Counts must be whole numbers, percentages cannot exceed 100, and page positions
start at one. Fractional percentages, periods and resolutions use invariant decimal
notation. Explicit zero quantities are preserved, including ONIX's unlimited-user
and perpetual-license conventions; they are not changed into another status.

Use `Time(unit, timeSpan)` for `MediaDuration`, `StartTime` or `EndTime`.
Durations require whole seconds; positions support centiseconds. Values must be
nonnegative and below 1000 hours. Output uses ONIX's `HHHMMSS` or `HHHMMSScc`
notation, preserving required leading zeros and rejecting excess precision rather
than rounding. Use `Date(unit, dateOnly)` for `ValidFrom` or `ValidUntil`; output
uses `YYYYMMDD`.

Page and media start positions require an explicit end, extent or percentage.
End positions require a start. Percentage-per-period limits require a days, weeks
or months limit. Reversed page, time and date bounds are rejected. Publishers must
supply appropriate fixed-page positions and media bounds; OfficeIMO does not
infer them from the EPUB or verify them against the collateral's source.

`Limited` requires a quantitative limit or expiry. `Unlimited` and `Prohibited`
can carry date boundaries but no quantitative limits. `NoConstraints` is an
explicit standalone unlimited assertion without limits. Text-and-data-mining
assertions use unlimited or prohibited status. Limited time licenses require a
period or expiry; limited multi-user licenses require a concurrent-user quantity.

`PrivatePurchaseAi` and `PrivateReadingAi` use codes introduced in codelist issue
73. The retained issue 72 schema rejects these codes; export continues to enforce
the caller-supplied schema. Their mapping is checked against the current vocabulary,
but acceptance with a current schema and by a recipient remains unqualified.
These specialized permissions describe exceptions to a broader mining prohibition;
the publisher supplies the complete applicable assertions.

Usage constraints belong to the collateral text, independently of product sales
rights. They serialize publisher assertions without enforcing access, granting
permissions, interpreting a license or assessing legal effect. With multiple
collateral licenses, ONIX associates the constraints with the current license.

#### Collateral licenses

Use `Licenses` to describe the publisher-supplied terms for an excerpt, description
or other collateral item. These assertions are separate from product sales rights
and do not change the EPUB package:

```csharp
var licensedExcerpt = new BookOnixCollateralText {
    Type = BookOnixTextType.Excerpt,
    Audiences = [BookOnixContentAudience.EndCustomers],
    Texts = [new("An excerpt supplied by the publisher.")],
    Licenses = [new() {
        Names = [new("Publisher excerpt terms", "eng")],
        Expressions = [new(BookOnixLicenseExpressionType.HumanReadable,
                           "https://example.org/excerpt-terms")],
        ValidFrom = new DateTime(2026, 1, 1),
        ValidUntil = new DateTime(2026, 12, 31)
    }]
};
```

Each item supports up to 16 licenses. Each license requires one to 16 plain-text
names, at most 100 UTF-16 code units each. Repeated names require distinct explicit
ONIX list 74 languages; a single name may omit its language. Names and expression
links share the collateral text budget.

A license accepts up to 16 distinct expression format/link pairs. Supported
[list 218 formats](https://ns.editeur.org/onix/en/218) are `HumanReadable`,
`ProfessionalReadable`, `AdditionalHumanReadable`, `AdditionalProfessionalReadable`,
`OnixPl`, `Odrl` and `AdditionalOdrl`. This profile accepts absolute HTTP(S) links
without credentials, using the existing 4096-character field bound. Links are
preserved and never fetched or interpreted. Additional-license formats describe
separately obtainable terms; their presence does not assert that they were acquired.

`ValidFrom` and `ValidUntil` are optional inclusive dates, emitted as roles 14 and 15
with day precision. Reversed dates are rejected; equal dates describe one day.
When neither date is supplied, ONIX treats the license as effective when the
message is sent. Date periods are not rewritten into another role to satisfy a schema.

The supplied schema remains authoritative for export validation. The retained
ONIX 3.1.2 schema rejects repeated license date roles across sibling licenses,
including two licenses each with their own start and end dates, despite the
specification allowing multiple validity periods. Such input raises a schema
validation error; OfficeIMO does not discard dates or bypass validation. Single
licenses and open-ended transitions with distinct date roles are qualified against
that schema. Multi-period acceptance with a current schema remains unqualified.
License metadata does not establish legal permission, enforce an embargo, select
a currently applicable license or validate the linked terms.

#### XHTML collateral variants

Use an explicit fragment when the description needs semantic formatting:

```csharp
var variant = new BookOnixCollateralTextValue(
    "<p>A <strong>formatted</strong> description.</p><ul><li>A feature</li></ul>", "eng") {
    Format = BookOnixCollateralTextFormat.Xhtml
};
```

XHTML variants emit `textformat="05"`. Input must be well-formed XML fragments,
not HTML requiring parser repair. Multiple elements and surrounding text are allowed.
Elements without an explicit namespace, in the standard XHTML namespace, or in the
ONIX reference namespace are normalized to the ONIX namespace used by its XHTML
subset schema. `xml:lang` becomes the subset's `lang` attribute; conflicting values
are rejected. The outer variant language remains an ONIX list 74 code. This is
semantic serialization, not byte-for-byte preservation of the original markup.

The authoring profile supports paragraphs/divisions, headings, ordered/unordered and
definition lists, block quotations, preformatted text, links, line breaks, rules,
common emphasis and code/phrase elements, and tables with captions, row groups and
column groups. Allowed attributes are `title`, `lang`, `dir`, link `href`/`hreflang`,
quotation `cite`, ordered-list `start`/`type`, cell `colspan`/`rowspan`, header-cell
`scope`, and column/group `span`, subject to the supplied schema's element rules.
Links and citations must be absolute HTTP(S) URLs without credentials. The profile
rejects styles/classes, identifiers/local anchors, images, active content, event
handlers, foreign elements/attributes, comments, processing instructions and DTDs.
No entities or resources are retrieved. Use numeric references or XML's built-in
entities; HTML-only entities such as `&nbsp;` are not defined.

Fragments need nonblank text and are bounded to 32 nested elements and 4096 XML
nodes before tree materialization. Existing source-text length and aggregate limits
include markup. For short descriptions, the 350-scalar limit counts decoded text,
including supplied whitespace, while excluding markup. `SourceTitles` remains plain
text only. Full-schema validation checks nesting and attribute values; recipient
rendering and acceptance are separate qualifications.

### Audience categories, ages and school grades

Use `Audience` for explicit readership assertions:

```csharp
var options = existingOptions with {
    Audience = new() {
        Categories = [new(BookOnixAudienceType.Children, IsMain: true),
                      new(BookOnixAudienceType.Teenage)],
        AgeRanges = [new(BookOnixAgeRangeType.InterestYears, Minimum: 10, Maximum: 14),
                     new(BookOnixAgeRangeType.ReadingYears, Minimum: 9, Maximum: 12)],
        GradeRanges = [new(BookOnixGradeSystem.UnitedStates, BookOnixGrade.Grade5, BookOnixGrade.Grade8)],
        Descriptions = [new("Readers of adventure and exploration", "eng")]
    }
};
```

All 13 [ONIX list 28](https://ns.editeur.org/onix/en/28) categories are supported.
Categories must be distinct, with at most one main audience. Descriptions are plain
text, not HTML, with ONIX list 74 language codes. A single description may omit its
language; repeated descriptions require a distinct explicit language on every entry.
Up to 16 descriptions are allowed; text fields retain the
4096-character bound. Omit `Audience` when making no assertion.

Use `Codes` to add national, educational or proprietary readership codes alongside
those general categories:

```csharp
var audience = new BookOnixAudienceMetadata {
    Categories = [new(BookOnixAudienceType.AdditionalLanguageTeaching, IsMain: true)],
    Codes = [
        new(BookOnixAudienceScheme.Cefr, "B2") { IsMain = true },
        new(BookOnixAudienceScheme.IntendedLanguage, "pol"),
        new(BookOnixAudienceScheme.Proprietary, "adult-learners") {
            SchemeName = "Publisher readership scheme", IsMain = true
        }
    ]
};
```

The supported [list 29](https://ns.editeur.org/onix/en/29) schemes are `Proprietary`,
`Btlf`, `Electre`, `Anele`, `Avi`, `Aws`, `FinnishSchoolLevel`, `CbgAgeGuidance`,
`BookData`, `AviRevised`, `JapaneseChildren`, `Cefr`, `IntendedLanguage`,
`SwedishCurriculum` and `Isced2011`. Up to 64 additional audience declarations are allowed. A proprietary code
requires a distinctive `SchemeName` agreed with recipients; other schemes do not
accept that field. Code values are preserved without interpretation or trimming,
with surrounding whitespace rejected. Duplicate scheme/name/value assertions are
rejected. Heading-only declarations are compared by scheme, name and language/text
pairs, regardless of translation order. At most one code per list 29 type may be main, including across differently
named proprietary schemes; a general ONIX category can also be main independently.

CEFR values are A1, A2, B1, B2, C1 and C2. Japanese children's codes require two
ASCII digits, and intended-language values require three lowercase ASCII letters.
Other external values receive text/XML validation only. These checks do not verify
current membership in externally maintained vocabularies, code allocation, or
recipient acceptance. Obtain those values from the scheme owner or recipient.

Both `BookOnixAudience` and `BookOnixAudienceCode` accept up to 16 `Headings`:
plain-text labels or translations of the audience designation. A single heading may
omit `LanguageCode`; repeated headings require distinct explicit ONIX list 74
languages. Headings preserve caller order and whitespace, use XML escaping, and
retain the 4096-character text bound. No automatic translation or code-to-label
mapping is performed.

Additional schemes may omit `Value` when headings carry the assertion:

```csharp
var familyAudience = new BookOnixAudienceCode(BookOnixAudienceScheme.Proprietary) {
    SchemeName = "Publisher readership scheme",
    Headings = [new("Families", "eng"), new("Rodziny", "pol")]
};
var children = new BookOnixAudience(BookOnixAudienceType.Children) {
    Headings = [new("Children", "eng"), new("Dzieci", "pol")]
};
```

A heading-only declaration emits no `AudienceCodeValue`. Supplying neither a code
nor a heading is rejected, as is an explicitly empty code. Generic categories keep
their typed list 28 code; headings add labels without changing that code. A heading
is scoped to its containing audience, while `Descriptions` describe the readership
of the product as a whole. Single-record message composition preserves both forms.

Age ranges distinguish interest in years or months from reading age in years.
At least one nonnegative integer bound is required. Equal bounds mean an exact age;
a lone minimum means “from”, a lone maximum means “to”, and different minimum/maximum
bounds form a closed range. Each range type may appear once. Interest months and
interest years cannot coexist. Following [ONIX list 30](https://ns.editeur.org/onix/en/30),
month-based interest ages allow a first value up to 36 and a second value up to 42.
Thus 36–42 months is valid, while an exact age of 42 months or a lone upper bound of
42 months is not.

`GradeRanges` adds school and college levels for `UnitedStates` (qualifier 11),
`CanadaExcludingQuebec` (26), and `China` (29). The first two use
[ONIX list 77](https://ns.editeur.org/onix/en/77); China uses
[list 227](https://ns.editeur.org/onix/en/227). Values are `Preschool` (P),
`Kindergarten` (K), then `Grade1` through `Grade17`, in that order. Their educational
meaning depends on the selected system; grades 13–17 denote tertiary levels.
The Canadian profile does not represent Québec's grading system.

Each system may appear once, with at least one bound. Equal bounds express an exact
grade; a lone minimum means “from” and a lone maximum means “to”. Closed ranges
must follow grade order, including preschool before kindergarten before grade 1.
Age and grade ranges may coexist. No age-to-grade conversion is performed.

Audience categories, age ranges and grade ranges are independent assertions. Supply an appropriate
range for children's, teenage and school material when known; export does not guess
one from a category or inspect the book to assess suitability. This profile does not
represent other national grade schemes, national statutory
ratings. Schema validity does not establish educational
suitability or recipient acceptance, and audience export does not change EPUB metadata.

### Adult-audience content advice

Supply `AdultRatings` for explicit publisher ratings using [ONIX list 203](https://ns.editeur.org/onix/en/203).
An explicit `GeneralAdult` category is required:

```csharp
var adultAudience = new BookOnixAudienceMetadata {
    Categories = [new(BookOnixAudienceType.GeneralAdult)],
    AdultRatings = [
        new(BookOnixAdultAudienceRating.Violence, IsMain: true),
        new(BookOnixAdultAudienceRating.OffensiveLanguage) {
            Headings = [new("Strong language", "eng")]
        }
    ]
};
```

The supported ratings are `Unrated`, `AnyAdultAudience`, `ContentAdvice`,
`SexualContent`, `Violence`, `DrugsOrAlcohol`, `OffensiveLanguage`, `Intolerance`,
`Abuse`, `SelfHarm`, `AnimalCruelty`, `Illness`, `DeathAndGrief` and `Suicide`.
The last two require recipients that recognize list 203 issue 74 or later.
These emit audience scheme 22, independently of general audience categories.

Ratings must be distinct, with at most one main rating. This export profile requires
`Unrated` and `AnyAdultAudience` each to stand alone; general and specific content
advice may be combined. Omitting `AdultRatings` makes no rating assertion, whereas
`Unrated` explicitly communicates code 00. Optional `Headings` follow the same
translation rules as category headings. OfficeIMO does not analyze the manuscript,
assign a national statutory classification or establish reader suitability.

### Reading and listening complexity

Use `Audience.Complexities` for publisher-supplied [ONIX list 32](https://ns.editeur.org/onix/en/32)
values, independently of audience categories, ages and grades:

```csharp
var readership = new BookOnixAudienceMetadata {
    Complexities = [
        new(BookOnixComplexityScheme.Lexile, "HL600L"),
        new(BookOnixComplexityScheme.FleschKincaid, "5.7")
    ]
};
```

The supported schemes are `FryReadability`, `IoeBookBand`, `FountasAndPinnell`,
`Lexile`, `Atos`, `FleschKincaid`, `GuidedReading`, `ReadingRecovery`, `Lix`,
`LexileAudio` and `LexileSpanish`. Deprecated separate Lexile code/number schemes
are omitted; use the combined measure. English-text, Spanish-text and listening
measures remain distinct assertions.

This profile accepts up to 64 distinct scheme/value pairs, each with at most
20 characters and no control characters or surrounding whitespace. Fry values
must be integers from 1 through 15; Reading Recovery values from 1 through 20.
Fountas and Pinnell levels must be `A` through `Z` or `Z+`. ATOS accepts decimal
scores from 0 through 17. Flesch-Kincaid accepts decimal scores, including negative
values and values outside the typical grade range. Decimal syntax uses a period,
without grouping separators or exponent notation, and is independent of system
culture. Supplied spelling is preserved in the output.

Other schemes carry the supplied external code without checking its vocabulary,
assignment, licensing or applicability to the book. The publisher must obtain and
verify those values. OfficeIMO does not calculate scores, equate different schemes,
infer age suitability or certify a leveling result. Schema validation establishes
the ONIX structure, not the correctness of an external measure.

### Collection membership

Declare collection identity and ordering explicitly. These fields do not change or
automatically project EPUB series metadata:

```csharp
var options = existingOptions with {
    Collections = [new() {
        Type = BookOnixCollectionType.Publisher,
        Title = "Collected studies",
        LanguageCode = "eng",
        Identifiers = [new(BookOnixCollectionIdentifierType.Proprietary,
            "studies", "Publisher catalog")],
        Sequences = [new(BookOnixCollectionSequenceType.Publication, "3"),
                     new(BookOnixCollectionSequenceType.Narrative, "2.1")],
        Contributors = [new("Alex Editor", BookOnixContributorRole.SeriesEditor)]
    }]
};
```

Up to 32 named collections are supported. Each can declare a subtitle, an ONIX list
74 title language, up to 16 identifiers and up to 16 sequence positions. Collection
types distinguish publisher series/sets, collections éditoriales, and ascribed
collections. An ascribed collection requires the defining party's `SourceName`.

Identifiers support all collection schemes in ONIX list 13: named proprietary IDs,
ISSN, ISBN-13, German National Bibliography, German Books in Print (VLB), Electre,
DOI, URN, Japanese magazine IDs, BNF control numbers, ARK resolver URLs and ISSN-L.
National catalog IDs retain the supplied text; allocation and authority-specific
syntax are the caller's responsibility. DOI values use bare `10.` names with a
numeric registrant prefix and nonempty suffix, not resolver URLs. URNs receive
RFC 8141 lexical checks, without namespace registration or namespace-specific
validation. ARKs require an HTTP(S) resolver URL containing `/ark:/`, a numeric
authority and a nonempty name. Japanese magazine IDs require five ASCII digits,
without an issue extension. Values are not fetched or resolved during export.
ISSN and ISSN-L shape and check digits are checked; an optional central hyphen is removed and a final `x` is
uppercased. Use ISSN-L when it differs from the serial ISSN. ISBN normalization uses the shared publishing validator. Checks establish
neither identifier allocation nor ownership. Use a collection ISBN only when the
collection is available as a single product. Each identifier type may occur once per
hierarchy level, except that different named proprietary schemes may coexist.
Set an identifier's `Level` when it identifies a particular level of a hierarchy;
that level must be present in the title. Scoped and unscoped identifiers for the
same type and proprietary scheme cannot coexist.

Sequence types cover title, publication, narrative, original publication, suggested
reading, suggested display and named proprietary ordering. Positions retain their
text: `2.1` is hierarchical, and `3.-.8` can omit an intermediate level. Components
must be ASCII digits or a hyphen, separated by dots. Each sequence type/name may
occur once. Named proprietary identifiers and sequences require a name; standard
types omit it. All text fields retain the 4096-character bound.

Each collection can carry up to 100 ordered `Contributors`, using the same person or
organization credit model as product credits. `SeriesEditor` writes ONIX role `B09`.
Collection credit numbering starts at 1 for each membership. Credits are never copied
between the product, collections and EPUB metadata; place them according to the
recipient's requirements. An empty list makes no assertion. `NoContributors = true`
explicitly asserts no collection contributors and cannot accompany credits.

For structured collection titles, use `TitleElements` instead of the simple `Title`, `Subtitle`,
`LanguageCode` and `TitleSorting` fields:

```csharp
var collection = new BookOnixCollection {
    Type = BookOnixCollectionType.Publisher,
    TitleElements = [
        new() { Level = BookOnixCollectionLevel.Collection,
                Title = "Collected studies", LanguageCode = "eng" },
        new() { Level = BookOnixCollectionLevel.Subcollection,
                Title = "Historical studies", PartNumber = "Series II", LanguageCode = "eng" },
        new() { Level = BookOnixCollectionLevel.SubSubcollection,
                PartNumber = "Part 3" }
    ],
    Identifiers = [new(BookOnixCollectionIdentifierType.Issn, "0317-8471") {
        Level = BookOnixCollectionLevel.Subcollection
    }],
    Frequency = BookOnixCollectionFrequency.Annual
};
```

The list holds one element per represented level, up to five. Subcollections and
sub-subcollections must include their series parent levels. List order determines display order and writes consecutive
`SequenceNumber` values; it can differ from hierarchy order. Each series level needs
a title, a part designation (including its caption), or both. Its optional language
applies to its title, subtitle and part designation; languages are not inherited
between levels. The product title remains separate. Collection-level alternative
title types are outside this profile.

`MasterBrand` and `Universe` add explicit ONIX levels `05` and `07` to `TitleElements`.
They require a nonblank `Title` and can appear alone or alongside series levels.
Neither is treated as a parent of the series or of the other identity. For example:

```csharp
var branded = new BookOnixCollection {
    Type = BookOnixCollectionType.Publisher,
    TitleElements = [
        new() { Level = BookOnixCollectionLevel.MasterBrand, Title = "Voyager Tales" },
        new() { Level = BookOnixCollectionLevel.Universe, Title = "Orbital Commons" },
        new() { Level = BookOnixCollectionLevel.Collection, Title = "Early readers" }
    ]
};
```

This profile writes these identities in `Collection` composites, keeping the product
title separate. Use separate `Collections` entries for independent brands or universes
at the same level. Identifiers can select either level when it appears in that entry's title;
existing scheme and scope checks apply. These are publisher-supplied identities,
not inferred licensing, ownership, or associations from EPUB text.

`Frequency` declares the schedule of successive products in the collection. It
supports the [ONIX list 259 values](https://ns.editeur.org/onix/en/259), including
irregular, explicitly unknown and no future publications. Omitting it makes no
schedule assertion. `TwiceYearly` and `EveryTwoMonths` distinguish two from six
publications per year; `MoreOftenThanWeekly` includes daily publication. Frequency
is not inferred from publication dates and does not assert product availability.

`NoCollection = true` explicitly asserts no collection membership and cannot accompany
`Collections`. An empty list with the default `NoCollection = false` makes no assertion.
Collection claims and recipient acceptance remain the publisher's responsibility.
The [ONIX collection types](https://ns.editeur.org/onix/en/148),
[title levels](https://ns.editeur.org/onix/en/149),
[contributor roles](https://ns.editeur.org/onix/en/17),
[identifier schemes](https://ns.editeur.org/onix/en/13) and
[sequence types](https://ns.editeur.org/onix/en/197) define the trade semantics.

### Edition metadata

`Edition` describes the publication edition independently of project revision history:

```csharp
var options = existingOptions with {
    Edition = new() {
        Types = [BookOnixEditionType.Revised, BookOnixEditionType.Annotated],
        Number = 2,
        VersionNumber = "1.2",
        Statements = [new("Second revised and annotated edition", "eng"),
                      new("Drugie wydanie", "pol")]
    }
};
```

Numbered editions use a positive integer. A minor version requires that number and
is preserved as text. Statements are complete display descriptions, serialized as
plain text with optional ONIX list 74 language codes. They are not interpreted as
HTML. Up to 16 statements are allowed. Repeated statements require distinct explicit
languages; a single statement may omit its language. Each text field is limited to
4096 characters.

The supported [list 21](https://ns.editeur.org/onix/en/21) characteristics are abridged,
unabridged, annotated, revised, enlarged, illustrated, critical and new. Types must
be distinct; abridged and unabridged conflict. `New` cannot accompany a more specific
type or edition number. Set `Edition = new() { NoEdition = true }` only when explicitly
asserting that no edition information applies; it cannot accompany edition details.
Omitting `Edition` makes no assertion. These values do not change EPUB metadata,
assign a new ISBN, establish the truth of an edition claim, or substitute for a
recipient's business rules.

### Multi-product ONIX messages

Compose exported records into one message with `BookOnixMessage.Create`:

```csharp
// Both options use the same SenderName and SentAt, and select distinct edition ISBNs.
var first = firstBook.ExportOnix(firstOptions, schemas);
var second = secondBook.ExportOnix(secondOptions, schemas);
var message = BookOnixMessage.Create([first, second], schemas);
File.WriteAllBytes("catalog.onix", message.Bytes);
```

The composer preserves product order and complete product XML, then validates the
combined message against the supplied schema. All serialized headers must match;
it does not choose a sender or timestamp on the publisher's behalf. Repeated record
references or ISBNs are rejected. Each result's ONIX and EPUB bytes must still match
its hashes captured at export time.

`message.Products` retains the original export results, including each EPUB,
writer report, import diagnostics and loss acknowledgment. The collection is
snapshotted; its results' byte arrays remain mutable. Do not modify inputs during
composition, and keep exported bytes unchanged when using their recorded hashes.
Composition accepts 1–1000 records, at most 16 MiB of source ONIX XML, and at most
16 MiB of combined XML. Individual exports retain their 1 MiB limit. Composition
does not submit files or obtain recipient acknowledgment.

### ONIX block updates and record deletions

Create changes from complete `ExportOnix` results. Select entire blocks to replace;
omitted blocks remain unchanged at the recipient. Clearing a block is a separate,
explicit instruction:

```csharp
var current = book.ExportOnix(options, schemas);
var update = BookOnixMessage.CreateBlockUpdates([
    new(current) {
        ReplaceBlocks = [BookOnixBlock.DescriptiveDetail, BookOnixBlock.PublishingDetail],
        ClearBlocks = [BookOnixBlock.CollateralDetail]
    }
], schemas);
File.WriteAllBytes("update.onix", update.Bytes);

// Only for a metadata record issued in error, not a book withdrawn from sale.
var deletion = BookOnixMessage.CreateDeletions([
    new(current) { Reasons = [new("Record issued in error", "eng")] }
], schemas);
File.WriteAllBytes("delete.onix", deletion.Bytes);
```

Block updates use notification `04`; record deletions use `05`. Each factory creates
one kind of message, exposed by `Kind`. They retain the same header matching,
identity, source-integrity, schema, count and byte limits as `Create`. `Products`
holds the original complete exports and EPUB evidence, not partial record copies.

Every selected replacement must exist in the source and is copied in full,
including unchanged fields. `ProductSupply` block selection copies **all** unnamed
source markets. Named markets use the explicit selections below. Only `CollateralDetail`,
`PromotionDetail`, `ContentDetail`, `RelatedMaterial` and `ProductionDetail` can be
cleared. Empty selections, duplicate blocks and overlapping replace/clear requests
are rejected. A missing replacement is an error, never an inferred clear.

Deletion reasons are optional plain text: at most 16 translations of 100 UTF-16
code units each. Multiple translations require distinct three-letter ONIX language
codes, checked against the supplied schema. Product cancellation, withdrawal from
sale and out-of-print status belong in publishing and availability metadata.

These operations do not compare a recipient's existing record, discover changes,
sequence deliveries or transmit deletions. Supply a complete current block, retain
stable record references, and agree update handling with the recipient before
delivery. See [BIC's block-update guidance](https://bic.org.uk/wp-content/uploads/2025/06/BIC_DRE_Delta-Files-vs.-Block-Updates.pdf).
Schema validation is not recipient acceptance.


Set `BookOnixSupply.MarketReference` to a permanent, product-scoped identifier to
address markets individually. References are optional for complete exports, unique
within a product and limited to 100 UTF-16 code units. OfficeIMO preserves them
exactly and does not derive them from territory, supplier or array position.

```csharp
// The complete source export contains named supply declarations.
var marketUpdate = BookOnixMessage.CreateBlockUpdates([
    new(current) {
        ReplaceMarketReferences = ["uk-direct"],
        RemoveMarketReferences = ["former-eu-distributor"]
    }
], schemas);
```

A selected replacement copies the complete matching `ProductSupply`. A removal
emits only its `MarketReference`; omitted named markets remain unchanged at the
recipient. Removal references may be absent from the current source, allowing a
previously supplied market to be retired. This does not verify recipient state or
change publishing status, availability or sales rights.

Per-market operations require every source supply to be named, accept at most 32
combined replacements/removals, and reject missing replacement references,
duplicates and replace/remove overlap. They may accompany other block changes,
but cannot accompany a whole `ProductSupply` selection. Whole supply selection
rejects named markets to avoid implying that omitted named markets are deleted.
Replacements retain selection order, followed by removals in selection order.
Existing feeds must agree stable market identities with their recipient before
switching from unnamed to named supply updates.

### ONIX sales restrictions

Both `BookOnixSalesRights.Restrictions` and `BookOnixSupply.Restrictions` accept
explicit non-territorial sales restrictions. A rights restriction applies within
its rights territory; a supply restriction applies to the entire supply market.
They share one serializer and do not infer or enforce purchasing eligibility.

```csharp
var restriction = new BookOnixSalesRestriction(BookOnixSalesRestrictionKind.RetailerExclusive) {
    Outlets = [new() { Name = "Example Books", Identifiers = [
        new(BookOnixSalesOutletScheme.Proprietary, "store-1") { SchemeName = "Publisher outlets" }
    ] }],
    Notes = [new("Exclusive launch partner", "eng")],
    ValidFrom = new DateTime(2026, 10, 1),
    ValidUntil = new DateTime(2026, 10, 31)
};
// Assign [restriction] to the relevant rights or supply record's Restrictions property.
```

The digital-download profile supports [list 71](https://ns.editeur.org/onix/en/71)
codes 00–02, 04–16, 20–23 and 99. Internal-use-only code 03 and print-on-demand
codes 17–19 are excluded. `Unspecified` needs a note. Retailer-specific and selected
subscription-service restrictions need at least one named or identified outlet.
`NoRestrictions` is an explicit assertion; an empty list makes no assertion.

Each territory or market accepts up to 32 restrictions. Each restriction accepts
16 outlets and 16 translated notes; repeated notes require distinct
explicit language codes. Notes allow 300 decoded UTF-16 code units, outlet names 200,
and identifiers and proprietary scheme names 100. The combined restriction text
budget across rights and supply is 524,288 UTF-16 code units; the existing XML byte
limit still applies. Effective dates may be open-ended or equal, but cannot run
backwards. Directly opposing channel assertions within the same restriction list are rejected
when their inclusive date ranges overlap. An unrestricted assertion cannot overlap another restriction
or identify a restricted set of outlets. Other business-rule interactions are not
resolved automatically.

Outlets support a name, up to eight identifiers, or both. Identifier schemes are
proprietary (with a scheme name), ONIX list 139, GLN and SAN. Validation is lexical:
three uppercase alphanumeric characters for ONIX codes, 13 digits for GLN, and
seven digits for SAN. It does not verify codelist membership, check digits,
assignment, ownership or outlet existence. Distinct proprietary schemes may coexist;
repeated identifier schemes are rejected. Optional outlet-name language requires
a name. Recipient eligibility enforcement is outside this profile.

Notes default to literal plain text. Set `Format = BookOnixCollateralTextFormat.Xhtml`
for a well-formed fragment using the same bounded XHTML profile as collateral text:

```csharp
var formattedNote = new BookOnixSalesRestrictionNote(
    "<p>Only <strong>approved</strong> outlets &amp; partners.</p>", "eng") {
    Format = BookOnixCollateralTextFormat.Xhtml
};
```

XHTML notes allow at most 4,096 UTF-16 source units and 300 decoded text units;
markup overhead counts toward the combined restriction text budget. Whitespace is
preserved. The shared parser normalizes supported namespaces and rejects active
content, unsafe links, declarations, comments and unsupported elements or attributes.
The supplied schema checks XHTML nesting. Plain-text notes retain literal markup
characters and their existing 300-unit source limit. Recipient rendering of
formatted notes remains a separate qualification step.

Use `BookOnixSupply.MarketSegments` when channel restrictions differ across parts
of one supply territory:

```csharp
var segments = new BookOnixMarketSegment[] {
    new() {
        Territory = new() { Regions = ["US-CA"] },
        Restrictions = [new(BookOnixSalesRestrictionKind.LibrariesOnly)]
    },
    new() {
        Territory = new() { Countries = ["US"], ExcludedRegions = ["US-CA"] },
        Restrictions = [new(BookOnixSalesRestrictionKind.ExceptLibraries)]
    }
};
// Set MarketSegments = segments on a supply whose Territory is Countries = ["US"].
```

Supply-wide restrictions apply to every segment and are checked together with its
local restrictions. Up to 32 segments must form a disjoint, complete partition of
the supply territory; gaps, overlaps and outside territory are rejected. An empty
segment list keeps the single-market behavior. Each combined restriction list is
limited to 32 entries, and repeated supply-wide text counts toward the output text
budget. A segment without local restrictions makes no additional assertion.

Segments serialize as sibling `Market` composites under one `ProductSupply`.
Supplier, availability, prices and the optional `MarketReference` remain shared;
prices still refer to the complete supply territory unless explicitly narrowed.
A market update replaces all segments together. Use separate supply declarations
when supplier, availability, prices or update identity need to differ. Recipient
interpretation of segmented markets requires separate acceptance evidence.

Restrictions survive complete-record composition, publishing-block replacement
and market updates. Neither these assertions nor schema validation establish
recipient acceptance or the validity of a commercial agreement.

## Optional checkpoints


Set `ResumeFrom = "PDF-State/plan.json"` on `OfficeBatchOptions` for restartable execution. Source, output and checkpoint trees must be separate local folders. For selected HTML files and Markdown files with local resources enabled, output and checkpoint folders must also be outside each file's resource tree, including an explicit Markdown `BaseDirectory`. Checkpoint jobs require `Fail`: recorded completed artifacts are immutable and verified by source, rendering-settings, local-resource and output hashes before reuse.

Checkpoints support built-in routes. Registered adapters require an ordinary batch because their captured runtime configuration cannot be fingerprinted. An explicit registered route with checkpoints is rejected before execution; a registered input discovered in a mixed checkpoint batch reports a failed item without publishing it.

Before publication, the runner flushes validated staged output and records its hash and staging identity. Restart can finish that recorded move or verify an output moved before the final receipt was written. Changed completed sources or settings, altered/missing outputs and outputs without a bound receipt fail the item for inspection. `RetryFailed` permits retrying recorded failures, including corrected failed inputs. Completed files and recorded pending publications survive cancellation. An interruption before publication intent is recorded can leave a hidden staging file; inspect it before removing it.

Checkpoint reuse verifies a **recorded artifact**; it does not rerender it or promise that a newer renderer would produce identical bytes. Compatible engine updates do not invalidate completed receipts. The checkpoint schema, host, source/output roots, target and per-item rendering inputs define compatibility. Execution concurrency, selection and byte/file budgets may change; the new budgets still apply when verifying artifacts. New source files are discovered on each run.

HTML and enabled local Markdown resources are conservatively fingerprinted within the source root, with at most 256 regular files and an aggregate input-byte budget. Every filename is included because Markdown identifies image formats from their bytes. Resource trees cannot contain links; checkpointed Markdown also requires `RestrictLocalImagesToBaseDirectory`. A changed CSS, image or font invalidates reuse. Checkpoints exclude remote resources and runtime resource, text-shaping or cryptography callbacks because their output cannot be identified from captured settings; use an ordinary batch or the native adapter for those cases. Workflow HTML resource resolution remains scoped to the source; custom HTML resolvers belong to the native adapter.

Per-document defaults are 512 MiB input and 256 MiB output; concurrency accepts 1–32. `MaxFiles` bounds discovered files, including skipped files, and defaults to one million. The whole selection is read before the first conversion: a run that exceeds this bound, or in which two inputs would write the same file, stops before anything is written. `FileConflict = OfficeFileConflictPolicy.Rename` numbers shared names instead. These are configurable resource bounds, not throughput guarantees. TXT defaults to strict BOM-aware decoding, literal markup, tab expansion and bounded wrapping; `PlainText` carries its encoding and layout limits. Legacy DOC import loss blocks output unless `WordLoad = new WordLoadOptions { FailOnLoss = false }` accepts reported reductions.

`IProgress<OfficeBatchItemReport>` callbacks can arrive concurrently; consume or stream them without retaining a whole inventory. The result contains bounded counts. Checkpoints retain up to 32 non-information diagnostics, including source, loss kind and location, and report truncation. Changing the XML-part budget invalidates reuse for routes governed by that budget; existing artifacts remain protected. A host can supply `PublicationGuard` to protect output and checkpoint destinations. Conversion completion retains each adapter's fidelity limits and does not prove exact Microsoft Office pagination.

Studio exposes **Convert → Batch PDF export**. The CLI uses `officeimo workflow batch`; PSWriteOffice uses `Convert-OfficeDocument -Path <folder> -To Pdf -OutputDirectory ...` (add `-Recurse` or `-Extension` to choose files) or selected file pipelines on PowerShell 7.4 or newer.

## Email evidence and conversation dossiers


`EmailEvidenceWorkflow` produces a portable ZIP containing `report.html`, `report.md`, `manifest.json`
and an optional `report.pdf`. Reports include From/To/Cc, sent and received dates, attachment indexes,
source fingerprints, protection classification, diagnostics and explicit body clipping. The body is
semantic text from `OfficeIMO.Email.Html`, escaped for display; original formatting and embedded images
are omitted. Attachment payloads and original messages stay outside the ZIP. The workflow reads local
content without network access, signature verification, decryption or certificate discovery.

```csharp
var evidence = EmailEvidenceWorkflow.Create("message.eml");
File.WriteAllBytes("message-evidence.zip", evidence.ToZipBytes());

using var mailbox = OfficeIMO.Email.Store.EmailStore.Open("archive.pst");
var selected = mailbox.EnumerateItems().First().Id;
var dossier = EmailEvidenceWorkflow.CreateConversation(mailbox, selected,
    new EmailEvidenceOptions { MaxItemsScanned = 10_000, MaxMessages = 100 });
File.WriteAllBytes("conversation.zip", dossier.ToZipBytes());
```

Conversation selection reuses the existing graph. Messages are chronological; thread links retain their
evidence and heuristic status, and missing or ambiguous parents remain visible. `GraphComplete` reports
the graph owner's coverage. Each message is projected under the body/report bounds before the next body
is read; eager store formats retain their own bounded opening behavior. Embedded attachments are classified
from available MAPI metadata even when their nested payload is not read. A file fingerprint hashes the same open source before and after parsing;
a store fingerprint uses the store's durable source contract, including its composite directory hash.
Hashes identify source bytes and resident attachment payloads; they do not certify message authenticity.
Deferred attachment streams are not opened for hashing. Report fields use bounded display values,
diagnostics retain a sample of up to 500 entries with the total count, and PDF conversion diagnostics
are included in the manifest. `EmailEvidenceOptions` controls input, body, graph, report, page and output
bounds. Outputs are created in memory; applications choose and authorize their publication destination.

## Invoice inspection, conversion and rendering


`OfficeInvoiceBufferWorkflow` composes the typed invoice model, optional standards
validator and PDF adapter. It accepts captured XML bytes and returns an operation
report without reading paths, fetching invoice links or publishing files:

```csharp
using OfficeIMO.Invoicing;
using OfficeIMO.Workflows;

var target = new InvoiceXmlOptions {
    Release = InvoiceSpecificationRelease.En16931_1_3_16,
    Syntax = InvoiceSyntax.Ubl,
    Profile = InvoiceProfile.En16931
};
var request = new OfficeInvoiceWorkflowRequest(
    File.ReadAllBytes("invoice.xml"),
    OfficeInvoiceWorkflowOperation.Convert,
    target,
    inputName: "invoice.xml");
var result = await OfficeInvoiceBufferWorkflow.RunAsync(request);
foreach (var diagnostic in result.Diagnostics)
    Console.WriteLine($"{diagnostic.Location}: {diagnostic.Message}");
if (result.Succeeded)
    File.WriteAllBytes("converted.xml", result.ToOutputBytes()!);
```

Inspection completion does not establish validity. Check `ModelValidation`,
`Source.HasCompleteMapping` and target diagnostics separately. Recognized
MINIMUM and BASIC WL inputs receive aggregate model checks without inventing
invoice lines. Conversion and rendering block unmapped source data and
unsupported target fields; explicit lower-profile projection returns each
intentional reduction as a warning.

Select `Validate`, `RenderPresentationPdf` or `RenderHybridPdf` for the other
operations. Rendering requires an explicit CII contract. Pass `PdfCreateOptions` with
the fonts your content needs and `InvoicePdfLayoutOptions` for appearance and
resource limits. The returned output XML is the same captured invoice used for
the visible PDF; hybrid output embeds those exact bytes.

For bounded header replacements that retain XML extensions, create a request with
`OfficeInvoiceWorkflowRequest.ForSourceEdit(xml, new InvoiceSourceEdits(number:
"INV-002"))`. The file equivalent is
`OfficeInvoiceFileWorkflowRequest.ForSourceEdit("invoice.xml", "edited.xml",
edits)`, which uses the same output preflight and atomic publication contract.
`EditSource` retains the original syntax/profile and accepts no conversion target.
Its `Succeeded` status means every requested edit completed; model and mapping
findings can still contain errors. `Source` and `ModelValidation` describe the
edited XML, or remain unavailable when its retained data exceeds the semantic
mapper. Passing an explicit validation release and validator requires the exact
edited XML to pass schema and business rules before any artifact is returned.
See the [source-editing contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Invoicing/README.md#read-and-edit-safely)
for supported fields, representations and bounds.

Standards validation requires both `validationRelease` and a configured
`InvoiceValidator` supplied to `RunAsync`. A requested validator that is missing,
or a schema/business-rule stage that does not pass, blocks output. Otherwise
`SchemaStatus` and `BusinessRulesStatus` explicitly report `NotRun`. For writing
operations, `StandardsValidation.Sha256` identifies the output XML validated
before artifact generation; it does not certify the PDF's conformance.

`RunBatchAsync` preflights requests before executing them, preserves input order,
and observes cancellation between bounded owner operations. Defaults are 256
requests, 64 MiB of combined XML input and 64 MiB of retained output artifacts.
`ContinueOnFailure` controls whether subsequent items run. An item exceeding the
output budget returns diagnostics and no artifact bytes. Cancellation throws
`OperationCanceledException`; hosts remain responsible for collision policies
and safe output publication.

`OfficeInvoiceFileWorkflow` provides that local-file adapter. Its immutable
`OfficeInvoiceFileWorkflowRequest` captures paths and the same target and render
settings. It preflights all inputs and destinations, applies the combined batch
budgets, then creates each successful artifact through the shared atomic writer.
Existing destinations and colliding batch outputs are rejected. It never
overwrites inputs or existing files; batch publication is per item rather than a
transaction. `OfficeInvoiceFileWorkflowResult` keeps publication errors separate
from the model and standards evidence in `Workflow`.

For a desktop host with local or provider-backed storage, use
`OfficeWorkflowRunner.RunInvoiceAsync` with `OfficeInvoiceStorageWorkflowRequest`:

```csharp
var storageResult = await new OfficeWorkflowRunner().RunInvoiceAsync(new() {
    InputPath = "invoice.xml",
    Operation = OfficeInvoiceWorkflowOperation.EditSource,
    SourceEdits = new InvoiceSourceEdits(number: "INV-002"),
    OutputPath = "invoice.edited.xml",
    FileConflict = OfficeFileConflictPolicy.Rename
});
```

The adapter captures at most 16 MiB of input, clones render settings before
acquisition, and verifies source contents and physical identity again before
publication. Local output supports fail, numbered-copy and atomic replacement
policies. It protects source aliases and asks the supplied publication guard
about the final destination. Provider inputs use reopenable
`OfficeWorkflowStreamInput`; provider output uses `OfficeWorkflowStreamOutput`
with explicit `Replace` after the host obtains direct-write consent. A durable,
hash-verified XML or PDF recovery copy precedes provider creation/writing. Failed
or unverified provider publication returns `Unconfirmed` with retained recovery;
it cannot promise atomic replacement or rollback. Read `Workflow` for invoice
evidence and `Status`, `Diagnostics` and `Recovery` for storage outcomes. The
default retained output limit is 64 MiB. Cancellation before publication returns
`Canceled` and removes temporary staging.

## Project reports and table exchange


A calculated Project view saves to each report format with one call:

```csharp
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;
using OfficeIMO.Workflows;

using var project = ProjectDocument.Load("delivery.xml");
var schedule = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
schedule.Report.ThrowIfErrors();
var view = project.CreateView(new ProjectViewOptions {
    Kind = ProjectViewKind.TaskUsage,
    Timescale = ProjectViewTimescale.Week
}, schedule);
view.SaveAsPdf("delivery.pdf");
view.SaveAsHtml("delivery.html");
view.SaveAsWord("delivery.docx");
view.SaveAsPowerPoint("delivery.pptx");
view.SaveAsExcel("delivery.xlsx");
```

Each call returns an `OfficeConversionReport` and has stream and async forms. `ToWord`, `ToPowerPoint`, `ToExcel`, `ToPdf` and `ToHtml` return the document instead of saving it.

`view.ToImages(options)` returns one result per page in the format set by `ProjectImageExportOptions.Format`. Supply an `OfficeRenderingProfile` with the required fonts for explicit Unicode coverage. Word and PowerPoint reports include chart images followed by editable data tables. Excel reports separate report values, usage, status/groups, baseline dates, and dependencies into editable worksheets. These exports do not reconstruct Microsoft Project's saved views or native styles.

Project image exports default to 96 DPI (`Scale = 1`), rendered from the drawing at the requested density. Choose a shared quality preset for denser images:

```csharp
using OfficeIMO;
using OfficeIMO.Project;
using OfficeIMO.Workflows;
using OfficeIMO.Drawing;

var imageOptions = new ProjectImageExportOptions { Format = OfficeImageExportFormat.Png }
    .Quality(OfficeImageExportQuality.Screen);
var images = view.ToImages(imageOptions);
OfficeConversionReport saved = view.SaveAsImages("project-pages", imageOptions);
```

The presets are `Preview` (96 DPI), `Screen` (192 DPI), and `Print` (300 DPI). `ToImages` returns encoded bytes, pixel dimensions, density, and diagnostics; its consumer overload streams results under shared batch limits. Supply `ProjectImageExportOptions` to select fonts, explicit density, pixel limits, or a rendering deadline. Oversized Project images are reduced in scale with a diagnostic by default; choose `RasterOverflowBehavior.Throw` to reject them instead. Use SVG for zoomable vector text and geometry. Enlarging an existing PNG beyond its pixel dimensions still magnifies its pixels.

For consistent typography, register both regular and bold TrueType faces in the rendering profile used for measurement and output. A regular face alone requires synthesized bold text; font substitution can change line wrapping. `ProjectWordExportOptions` and `ProjectPowerPointExportOptions` select chart images, data tables, and chart image quality for Word and PowerPoint. Set `IncludeCharts = false` for editable-table reports. A Table view always retains its primary editable content, including when only charts are selected.

Word tables repeat their headers and flow across pages. PowerPoint uses measured row heights to keep complete rows on each slide. Excel retains numeric and date cells, freezes the header row, and prints narrow reports in portrait and wider usage tables in landscape, with a report title and page numbers. Tables wider than eight columns print at full scale across pages; usage sheets repeat UID and name columns on horizontal continuations. Native Office exports retain fixed page dimensions; portable drawing exports can trim unused page height through `ProjectViewOptions.FitPageHeightToContent`.

`ExportTables` returns the plan's tasks, resources, assignments and calendars as tables that move to Excel or CSV and back:

```csharp
var export = project.ExportTables();
foreach (var finding in export.Report.Diagnostics)
    Console.WriteLine(finding.Message);
export.SaveAsExcel("project-data.xlsx");
foreach (var table in export.Tables)
    table.Table.ToCsv().Save(table.Kind + ".csv");
```

The report lists what the tables leave out, such as dependencies and baselines. To import rows, read them with `sheet.ToProjectTable()` or `csv.ToProjectTable()`, name the columns in a `ProjectMappedTable` and call `ProjectDocument.ImportTables`:

```csharp
using var workbook = ExcelDocument.Load("tasks.xlsx");
var tasks = new ProjectMappedTable(ProjectDataKind.Tasks, workbook.Sheets[0].ToProjectTable("A1:C20"), new[] {
    new ProjectDataColumn(ProjectDataField.Uid, "ID"),
    new ProjectDataColumn(ProjectDataField.Name, "Task"),
    new ProjectDataColumn(ProjectDataField.DurationMinutes, "Minutes")
});
using var imported = ProjectDocument.ImportTables(new[] { tasks }).Document;
```

Formula and error cells, and numbers that cannot be represented exactly, are rejected. Table import creates a new project and validates identity, references, units, and conflict policy. See [Project support](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md#portable-reports-and-mapped-data-exchange) for the full boundary.

## Review OCR before publication


`MakePdfSearchableAsync` captures recognition evidence before writing an output. Set `PdfSearchableWorkflowRequest.ReviewAsync` to choose eligible words, or `ReviewCorrectionsAsync` to return original eligible word instances mapped to their reviewed text. Choose one callback. An empty review selection deliberately preserves the source copy; a recognition result with no eligible words and no native source text fails before publication.

```csharp
request.ReviewCorrectionsAsync = (review, token) => {
    token.ThrowIfCancellationRequested();
    IReadOnlyDictionary<OfficeIMO.Pdf.Ocr.PdfRecognizedWord, string> reviewed = review.Ocr.Pages
        .SelectMany(page => page.Words).ToDictionary(word => word, word => word.Text);
    return Task.FromResult(reviewed);
};
```

A host review interface can edit dictionary values and exclude entries before returning them. Correction eligibility, text limits, source-identity checks, output conflicts, and publication guards apply to local files, provider outputs, and OCR sessions. Workflow diagnostics retain recognition warnings and page numbers. A nonrecoverable provider error prevents publication, and image recognition with no usable text does not create an empty success artifact. Successful publication means the reviewed artifact was saved; it does not certify recognition accuracy.

OfficeIMO Studio shows the source region, original recognition, editable replacement, confidence, and inclusion choice. Corrections persist across page navigation. **Next uncertain word** navigates low-confidence and sub-90% words without making rejected words eligible. The selected text can be extracted without creating a PDF or saved as a searchable layer; cancellation preserves the existing destination.

## Inspect concealed text in raster images


`OfficeRasterContentSafety` combines a caller-supplied `IOcrEngine` with decoded pixel evidence. It accepts one static raster image, normalizes it to a metadata-free PNG, and assesses every OCR line, word, or character span that includes bounded pixel or normalized geometry. Image metadata and unbounded provider text do not become visibility findings.

```csharp
using OfficeIMO.ContentSafety;
using OfficeIMO.Ocr;
using OfficeIMO.Workflows;

IOcrEngine engine = GetConfiguredOcrEngine();
byte[] source = File.ReadAllBytes("review.png");

var options = new OfficeRasterContentSafetyOptions {
    EnableOpaqueRectangleRedaction = true,
    MinimumOcrConfidenceForRedaction = 0.9
};

OfficeContentSafetyReport report = await OfficeRasterContentSafety.InspectAsync(
    source,
    engine,
    options,
    cancellationToken);

string[] approvedIds = report.Findings
    .Where(finding => finding.CleanupCapability == OfficeContentCleanupCapability.RedactRegion)
    .Select(finding => finding.Id)
    .ToArray();

OfficeContentCleanupResult result = await OfficeRasterContentSafety.RedactSelectedContentAsync(
    source,
    engine,
    new OfficeContentCleanupSelection(approvedIds),
    options,
    cancellationToken);
File.WriteAllBytes("review-redacted.png", result.Output);
```

The inspector reports nearly transparent, tiny, and low-contrast OCR regions using bounded geometry and conservative pixel evidence. Aggregate OCR text must be fully represented by accepted bounded spans after verified hierarchical duplicates are removed, and malformed Unicode is rejected before finding identities are derived. Redaction is deliberately disabled by default. When enabled, only sufficiently confident, currently matching findings can be selected; the workflow covers their bounded regions with the configured opaque color, emits a single-frame PNG derivative, reopens it, verifies every output pixel, and reruns OCR inspection under the same captured engine identity and capabilities. A selected region, including its configured padding, must not overlap any independently bounded recognized span that was not also selected. When a provider emits an aggregate line or word together with finer spans carrying the same line identity, the finer spans own overlap validation only when they fully reproduce the aggregate text. Cumulative limits bound both region-pixel work and OCR-region intersection comparisons. This is destructive rectangular coverage, not semantic image editing. Multi-frame images, unsupported geometry, oversized provider output, input or analysis work, provider errors or non-recoverable diagnostics, color-rendering metadata that is neither canonical sRGB nor normalized by the managed decoder, unsupported embedded orientation, and outputs where OCR still recognizes leaf text in a changed region all fail closed.

## Save a prepared scan copy


`ScanCleanup` creates a separate PDF containing the prepared page pixels. It uses the same page selection, region crop, perspective correction, and tonal settings as `OfficeIMO.Pdf.Ocr` preview. The source is protected from replacement. Native text, forms, links, signatures, and attachments are omitted from the raster copy, so callers must acknowledge that output contract.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.Workflows;

OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new() {
    Operation = OfficeWorkflowOperation.ScanCleanup,
    InputPath = "scan.pdf",
    OutputPath = "prepared-scan.pdf",
    ScanCleanup = new() {
        AcknowledgeRasterOutput = true,
        Preparation = new() {
            Dpi = 200,
            ReadOptions = new() { PageSelector = OfficePageSelector.From(1) },
            ScanProcessing = new() { Deskew = false, StraightenDegrees = 2, Gamma = 1.1 }
        }
    }
});
```

Set `ExpectedSourceSha256` to the SHA-256 hex digest of a reviewed snapshot to reject a source that changed before export. Provider inputs and destinations use the same snapshot, confirmation, recovery, and publication guards as other workflows. To retain the visible source and add searchable text, use the searchable OCR workflow instead.

## Optimize embedded Word images


```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Workflows;

var runner = new OfficeWorkflowRunner();
OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
    Operation = OfficeWorkflowOperation.OptimizeWordImages,
    InputPath = "input.docx",
    OutputPath = "optimized.docx", // .doc or .pdf also selects that output format
    FileConflict = OfficeFileConflictPolicy.Fail,
    WordImageOptimization = new WordImageOptimizationOptions {
        Mode = OfficeImageOptimizationMode.DownsampleAndRecompress,
        TargetDpi = 144,
        JpegQuality = 85
    }
});
```

The runner snapshots the source, optimizes through `OfficeIMO.Word`, reopens the staged output through its format owner, and publishes a separate copy atomically. Source replacement and publication over any batch source are refused. `AnalyzeWordImages` returns per-media diagnostics without publishing a file. Diagnostics include dimensions, formats, candidate metadata removal and whether each change was applied. Metadata removal produces a warning, and the inventory exposes `requiredStagedBytes` for budgeting. `RunBatchAsync` accepts up to 250 requests, snapshots options before execution, and publishes each item independently.

DOCX and supported legacy DOC inputs can produce DOCX, native DOC, or PDF. Incomplete legacy projections block output; analysis warns that its inventory covers only projected pictures. The native DOC writer preflights destination support. Word reports encoded-media savings; `InputBytes` and `OutputBytes` measure actual files. PDF generation after Word optimization retains its default image policy to avoid a second JPEG quality reduction. [Word image options and preservation rules](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.word-guide.md#images) apply to every host.

## Convert a document


The executable conversion routes run in process through the OfficeIMO format and
rendering packages. They do not launch an external office suite or document
converter. Independent producer files and compatibility checks belong to
validation; they are not prerequisites for running these conversions.


```csharp
using OfficeIMO;
using OfficeIMO.Workflows;

var runner = new OfficeWorkflowRunner();
OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "docx-pdf",
    InputPath = "report.docx",
    OutputPath = "report.pdf",
    FileConflict = OfficeFileConflictPolicy.Replace
});

if (!result.Succeeded) {
    throw new InvalidOperationException(result.Summary);
}

Console.WriteLine(result.OutputPath);
```

Use the front door for single conversions. It selects the route from the filenames;
set `OfficeConversionOptions.RouteId` when an extension pair is ambiguous.

```csharp
OfficeConversionReport result = await OfficeConverter.ConvertAsync("report.docx", "report.pdf",
    new OfficeConversionOptions {
        OutputProfile = OfficeConversionProfile.PrintReady, FileConflict = OfficeFileConflictPolicy.Replace
    }, cancellationToken);
```

`OfficeWorkflowCatalog.Routes` projects the complete canonical first-party
conversion catalog for discovery. `ExecutableRoutes` is the subset this local
runner can invoke. Route metadata includes accepted extensions, the owning
package, representative API and result contract, fidelity and support evidence,
known limits, browser and agent availability, and `CanExecute`.

Use `OfficeConversionOptions` for settings specific to a route. PDF input routes
accept `PdfLoad.PageSelector`. `PdfWord` and `PdfPowerPoint` expose editable or
visual import modes; visual pages accept `Dpi`. Excel-to-PDF supports worksheet-canvas or flowing-table layout, and
PDF-to-HTML supports semantic or positioned HTML. PDF output routes can request
verified lossless compression with `CompressPdfOutput`. The runner rejects options
and output profiles unsupported by the selected route.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;

OfficeConversionReport result = await OfficeConverter.ConvertAsync("source.pdf", "visual-pages.docx",
    new OfficeConversionOptions {
        PdfLoad = new PdfLoadOptions { PageSelector = OfficePageSelector.Parse("1-3,5") },
        PdfWord = new PdfWordExportOptions {
            Mode = WordPdfImportMode.VisualPages,
            PageImages = { Scale = 144D / 96D }
        }
    }, cancellationToken);
```

`OfficeWorkflowRunner.PreviewDocument(bytes, extension, cancellationToken)` creates
an in-memory sample of the first three pages of a PDF, DOCX, XLSX, PPTX, HTML, XPS, or OpenXPS
artifact. The sample includes rendering diagnostics and uses bounded input and
image sizes. HTML previews do not load external or sibling resources. Previewing
is a review aid; inspect the full saved document for whole-document fidelity.

`RunAsync` also exposes PDF inspection, comparison, optimization, repair planning, repair, and sanitization through typed operations. `ExportPdfPagesAsync` exports selected PDF pages as images, and `PrintPlan.Create` from `OfficeIMO.Printing` returns the placement of pages on print sheets.

`AssemblePdfAsync` combines supported PDFs, images, documents, folders, and archive bundles. It accepts ZIP, 7z, unencrypted single-volume RAR5, plain TAR, and TAR compressed with gzip, Zstandard, xz, lzip, LZ4, or bzip2. The same intake rules apply to bundles discovered in a source folder.

Compare selected rendered sequences and save the standalone report:

```csharp
OfficeWorkflowResult review = await OfficeWorkflow.Compare("current.pdf", "revised.pdf")
    .ComparePages(OfficePageSelector.Parse("120-124,last"),
        OfficePageSelector.Parse("121-125,last"))
    .To("review.html")
    .RunAsync(cancellationToken: cancellationToken);
```

The request properties are `ComparisonExpectedPages` and
`ComparisonActualPages`. Null selects all pages on that side. At most 100 selected
pages per side are admitted, including repeats, with existing pixel and output
budgets. Pages are paired by selection position; extra selected pages are
unmatched. The health metrics distinguish total pages, selected source page
numbers, paired pages and unmatched source pages. The report identifies both
compared snapshots by SHA-256. It reports ordinal rendered appearance rather than
semantic or moved-page changes. Neither input is rewritten; the output must be a
separate HTML destination.

Every workflow request runs with explicit input and output limits, cancellation, staged output validation, and a caller-selected collision policy. Single-artifact `OfficeWorkflowResult.OutputBytes` and `OutputSha256`, when available, describe the captured published bytes without reopening the final destination. Passwords remain request-only values and are not copied into diagnostics or results. PDF comparison accepts a separate `ComparisonPdfPassword` when the two inputs use different credentials.

Applications that keep documents open can set `PublicationGuard` on `OfficeWorkflowRequest`, `PdfAssemblyRequest`, and `PdfPageImageExportRequest`. Implement `IOfficePublicationGuard.CanPublishAsync` to check live ownership of the supplied absolute destination. For directory outputs, check whether publication would replace a directory containing an owned document. The runner calls the guard after validating the staged artifact and checks every numbered candidate: a denied destination fails `Fail` or `Replace`, while `Rename` tries the next name. Cancellation and guard errors stop publication. Provider directories publish each file once it passes its checks, so files published before the failure remain and are listed in the result. Calls can originate on worker threads, so UI hosts must dispatch ownership inspection to their UI thread. This is an application ownership check at publication time; it does not lock paths against concurrent external filesystem changes.

## Print a document

Printing is in [OfficeIMO.Printing](../Sources/OfficeIMO.Printing/README.md), which this package references. Its [guide](officeimo.printing-guide.md) covers printers, layout, checks, security and job tracking. Workflows adds the formats OfficeIMO converts to PDF:

```csharp
using OfficeIMO;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

var printers = new PrintService();
PrintRequest request = PrintRequest.FromFile("proposal.docx").WithConversion();
request.Layout.PagesPerSheet = 2;
request.Delivery.Duplex = PrintDuplex.LongEdge;

PrintResult result = await printers.PrintAsync(request);
foreach (OfficeDiagnostic note in result.Conversion?.Diagnostics ?? []) Console.WriteLine(note.Message);
```

`WithConversion` takes `OfficeConversionOptions`, and the result's `Conversion` holds the converter's fidelity report. It is null for PDF and image input, which prints without conversion. Use `ToPrintRequest()` to print an open Word document, workbook or presentation with its unsaved changes. A conversion failure throws `OfficeConversionException` before anything is sent.

## Save protected or unencrypted PDF copies


```csharp
OfficeWorkflowResult protectedCopy = await OfficeWorkflow.ProtectPdf("report.pdf",
    new OfficeIMO.Pdf.PdfStandardEncryptionOptions(documentPassword) {
        OwnerPassword = ownerPassword,
        AllowedPermissions = OfficeIMO.Pdf.PdfStandardPermissions.Print
    })
    .To("protected.pdf")
    .RunAsync(cancellationToken: cancellationToken);

OfficeWorkflowResult unencryptedCopy = await OfficeWorkflow
    .RemovePdfProtection("protected.pdf", ownerPassword)
    .To("unencrypted.pdf")
    .RunAsync(cancellationToken: cancellationToken);
```

Typed requests use `ProtectPdf` with `OutputEncryption`, or `RemovePdfProtection`, and `PdfOwnerPassword` for existing protection. The owner password takes precedence over `PdfPassword` for these operations. To replace existing protection, use `ProtectPdf(...).PdfOwnerPassword(currentOwnerPassword)`. Settings are copied before execution; passwords are not included in results or reports.

These operations create separate copies, preserve their sources, and use the PDF engine's authorization and rewrite-preservation policy. Existing signatures or other protected document structures may prevent a rewrite. AES-256 is the default; AES-128 and explicitly selected legacy RC4 follow the canonical encryption options. Output verification checks the document-open password, page count, encryption state, permissions, metadata protection, and preservation report before publication. A null PDF metadata-encryption flag means the standard default of encrypted metadata.

Only the `Faithful` profile applies. Input snapshots, byte limits during generation, output conflicts, provider confirmation contracts, recovery, and final publication guards follow the same runner behavior as other single-output operations. Cancellation is forwarded through security preflight, graph rewriting, preservation inspection, and publication.

## Convert a PDF to PDF/A


```csharp
OfficeWorkflowResult archive = await OfficeWorkflow.ConvertToPdfA("report.pdf",
        new OfficeIMO.Pdf.PdfAExportOptions {
            Profile = OfficeIMO.Pdf.PdfComplianceProfile.PdfA3B,
            Attachments = OfficeIMO.Pdf.PdfAAttachmentPolicy.Refuse
        })
    .To("report-archive.pdf")
    .RunAsync(cancellationToken: cancellationToken);

foreach (OfficeDiagnostic item in archive.Diagnostics.Where(item => item.Code.StartsWith("PdfA.", StringComparison.Ordinal))) {
    Console.WriteLine($"{item.Code} at {item.Location}: {item.Message}");
}
```

The typed request uses `ConvertToPdfA` with optional `PdfAConversion` settings; without them the library defaults apply (PDF/A-2b, attachments removed, installed fonts as substitutes). For an encrypted source, pass its owner password with `PdfPassword(...)`; the PDF/A copy is written without encryption. Settings are copied before execution.

The runner runs the same conversion as `PdfDocument.SaveAsPdfA` and copies its report into the result. Every change becomes a `PdfA.<change kind>` diagnostic, with Warning severity when it removed or approximated content. When the source cannot be converted without changing its content, the workflow fails with `UnsupportedInput`, publishes nothing, and lists one `PdfA.<refusal reason>` Error per violation. Each diagnostic carries its `Location` and, for indirect objects, an `objectNumber` detail. `ConversionEvidence` holds the same report with the profile and change and violation counts as facts.

Only the `Faithful` profile applies. The converted copy is reopened, must be unencrypted and keep the source page count, and is published through the same input snapshot, byte limits, conflict policy, provider confirmation and publication guards as other single-output operations. The output can never replace the source.

## Extract selected PDF pages


```csharp
OfficeWorkflowResult result = await OfficeWorkflow.ExtractPages("report.pdf", OfficePageSelector.Parse("5,1-2,5"))
    .To("selected-pages.pdf")
    .OnConflict(OfficeFileConflictPolicy.Rename)
    .RunAsync(cancellationToken: cancellationToken);
```

The equivalent typed request uses `Operation = OfficeWorkflowOperation.ExtractPages` and `PageSelector = OfficePageSelector.Parse("5,1-2,5")`. Page numbers are one-based; order and intentional repeats are preserved, up to 100,000 selected pages. Extraction uses the PDF engine's page-preservation policy and supports only the `Faithful` profile. It creates a separate PDF and does not permit replacing the source.

Document-relative pages work too, for example `OfficePageSelector.Parse("last,1-2")`.
`MaxExtractedPages` limits the resolved selection,
including repeated pages, before extraction. The selector is resolved against
the captured source, so the host does not need a separate pre-read.
`PdfSearchableWorkflowRequest.PageSelector` and `OfficeScanCleanupOptions.PageSelector`
provide the same captured-source selection for OCR and raster copies; they cannot
be combined with an absolute `ReadOptions.PageSelector`.

The runner snapshots local and provider inputs, checks for source changes before publication, bounds output serialization, and reopens the generated PDF before publishing. `InputStream`, `OutputStream`, `PublicationGuard`, and the result's publication and recovery states follow the same contracts as other single-output workflows. Cancellation is observed before and after synchronous page extraction and during serialization; it cannot interrupt the PDF engine while that synchronous step is running.

Hosts that restrict writable roots can implement `IOfficeWorkflowStagingGuard`
alongside `IOfficeWorkflowPublicationGuard`. The runner checks local destination
directories before and after creation, then checks the final publication path.
These are point-in-time checks; they do not lock filesystem identities against
concurrent changes.

## Save a certificate-signed PDF copy


Supply a caller-owned `IPdfExternalSigner` and `IPdfSignatureCryptographyProvider`. The PDF engine owns signature creation and inspection; the workflow captures the settings and publishes a separate output only after checking page count, signature structure, signature math, and document digests.

```csharp
OfficeWorkflowResult signedCopy = await OfficeWorkflow.SignPdf("report.pdf", signer,
    new OfficeIMO.Pdf.PdfExternalSignatureOptions {
        FieldName = "Approval",
        Reason = "Reviewed",
        VisibleAppearance = new() { PageNumber = 1, X = 36, Y = 36, Width = 180, Height = 48 }
    }, verifier)
    .To("signed-report.pdf")
    .RunAsync(cancellationToken: cancellationToken);
```

Keep the signer and verifier alive until the task completes. A host using `OfficeIMO.Security` can provide `PdfCmsExternalSigner` and `PdfCmsSignatureCryptographyProvider` adapters. The engine enforces the source document's permissions and certification policy; its current signing plan rejects documents that already contain a signature. Rejected requests leave the source and existing output unchanged.

`SignatureReport` reports certificate-chain, revocation, and timestamp evidence separately. Successful publication does not by itself establish certificate trust. A visible appearance identifies the signature on the page; it is not a substitute for cryptographic verification. On unconfirmed provider publication, the report describes the retained prepared artifact, not the destination's contents. Signing callbacks and cryptographic validation may be synchronous; cancellation is observed around those calls and prevents later publication.

## Split a PDF into consecutive parts


```csharp
PdfSplitWorkflowResult result = await runner.SplitPdfAsync(new PdfSplitWorkflowRequest {
    InputPath = "report.pdf",
    OutputDirectory = "report-parts",
    PagesPerDocument = 10,
    FileConflict = OfficeFileConflictPolicy.Rename
}, cancellationToken: cancellationToken);

foreach (PdfSplitFile file in result.Files) {
    Console.WriteLine($"{file.Path}: {file.PageCount} pages starting at source page {file.FirstSourcePage}");
}
```

The runner produces `part-001.pdf`, `part-002.pdf`, and subsequent parts in source order. Hosts can call `PdfSplitPlan.Create(pageCount, pagesPerDocument)` to preview the same filenames and ranges that execution uses. To split at chosen pages instead, such as top-level bookmarks, build `PdfSplitPlan.FromStarts(pageCount, starts)` from `PdfSplitStart(firstPage, title)` values and assign it to `PdfSplitWorkflowRequest.Plan`; parts are named `001-Title.pdf`, pages before the first start form a leading `part-001.pdf`, and the runner validates that the parts cover every source page exactly once in order and have unique file names. The runner generates and reopens one part at a time, checks the aggregate output budget before continuing, and publishes a local folder as a unit. `MaxParts` limits the output count. Cancellation is checked between parts and during file operations; the PDF engine's synchronous generation of one part must finish before cancellation can stop it.

For provider folders, supply `DirectoryOutput` and explicitly choose `Replace`. Each part is written and verified individually. Inspect `Status`, `Files`, and `OutputRecoveries`: verified parts remain available if a later write fails. Local directory recovery locations appear in diagnostic details when an interrupted replacement needs attention. `InputStream` and `PublicationGuard` use the same source verification and live ownership contracts as other workflows.

## Read provider-backed inputs


Set `InputStream` on an `OfficeWorkflowRequest` when a file picker or storage provider supplies stream access. Keep `InputPath` as the original location or absolute URI, and supply the display filename for format routing:

```csharp
var request = new OfficeWorkflowRequest {
    Operation = OfficeWorkflowOperation.Convert,
    ConversionRouteId = "docx-pdf",
    InputPath = selectedLocation,
    InputStream = new OfficeWorkflowStreamInput(selectedName, openSelectedReadStream),
    OutputPath = outputPdfPath
};
OfficeWorkflowResult result = await runner.RunAsync(request, cancellationToken: cancellationToken);
```

`openSelectedReadStream` is a `Func<CancellationToken, Task<Stream>>`. It must return a fresh readable stream with the provider's permission scope each time. The runner closes every returned stream, stages a bounded private input for the document engine, and verifies the provider's SHA-256 again after host authorization and before publication. An optional `expectedSha256` constructor argument binds execution to contents captured when the user selected the input. Revoked access, changed contents, cancellation, and exceeded limits prevent publication. This is a point-in-time content check; providers do not offer a shared filesystem lock or atomic compare-and-replace contract.

For provider selections with a local path, the runner captures file identity while the read stream's access scope is active. It reopens that access for source/output checks and host authorization, then rejects physical source replacement even when the new file has identical contents. Local provider destinations also receive a read-scope check before writing; a new file may report `FileNotFoundException`, while other access failures prevent publication.

Comparison accepts `ComparisonStream`. Assembly accepts `SourceStreams`, keyed by the exact original entries in `Sources`, and preserves input order and display names. Its provider staging shares the total input byte budget. A provider HTML stream can use embedded resources; selecting it alone does not grant access to neighboring images or stylesheets. A selected ZIP can carry relative resources through the existing bounded archive intake.

For a selected provider folder, set `PdfAssemblyRequest.SourceDirectories` with an `OfficeWorkflowDirectoryInput` keyed by its original `Sources` entry. Its enumeration factory returns `OfficeWorkflowDirectoryEntry` values with a relative path, original location, and reopenable file input; a null input denotes a directory. Enumerate parents before children, obey the supplied recursion and traversal limits, and never follow links. Keep item references available until the runner returns. The runner preserves the relative tree for HTML resources, enforces aggregate entry and byte limits, rejects unsafe or colliding portable names, and rechecks both membership and file contents before publication. Each re-enumeration must reflect current provider state, including newly returned file objects at an existing location.

Page-image export accepts `PdfPageImageExportRequest.InputStream` and applies the same bounded staging and provider-content check before publishing its filesystem output folder. For print preview, use `PrintPlan.Create(document, layout)` or `PrintJob.Create(document, layout)` with an already opened `PdfDocument`, so planning and rendering use the same snapshot, authentication and printing permissions.

Provider operations require an explicit output destination when they produce a file. Input staging is removed before publication or on failure; cleanup failures are reported. Report-only inspection and comparison may omit a destination.

## Write provider folders


Set `DirectoryOutput` on `PdfPageImageExportRequest` to write into a selected provider folder. Its `OfficeWorkflowDirectoryOutput` resolver receives each image filename and returns an `OfficeWorkflowDirectoryOutputFile` without modifying the provider. Existing children use their actual location. For new children whose location is assigned during creation, use the selected parent as the initial location and supply `OfficeWorkflowStreamOutput.PrepareDestination`; this callback creates the child after recovery is durable and returns its actual location. The runner authorizes that location before opening the write stream. Read factories must reopen the current child, not a cached copy of its bytes.

Provider folders require `Replace` and explicit consent. Each file is verified separately; cancellation or failure stops further writes without rolling back earlier ones. `Files` and `OutputBytes` describe verified outputs even when the batch does not complete. `OutputRecoveries` contains every retained recovery copy. Use these fields with `Status` rather than treating the folder as an atomic result. A recovery record for a newly created child identifies the selected parent and requested filename; successfully published files report their actual provider locations.

## Write provider-backed outputs


Set `OutputStream` on an `OfficeWorkflowRequest` or `PdfAssemblyRequest` to publish through a selected provider. Supply an `OfficeWorkflowStreamOutput` with the display filename, fresh read and write stream factories, and an `OfficeWorkflowOutputRecoveryStore` rooted in a private local directory. Set `OutputPath` to the original provider reference and `FileConflict` to `Replace`. The host must obtain explicit consent for a direct write and for the required local recovery copy.

The runner validates the complete artifact and retains a verified local copy before preparing a new provider child or opening the write stream. It closes the write stream and reads the destination back to verify its SHA-256. A verified write returns `Completed` with the provider reference in `OutputPath`. A failure after the write starts returns `Unconfirmed`, leaves `OutputPath` unset, and exposes the retained copy through `Recovery`. Cancellation after the write starts also returns `Unconfirmed`; it does not prove that the destination is unchanged. Do not automatically retry these results.

The store defaults to a 1 GiB aggregate admission limit and at most 100 records. `GetRecoveries()` restores available records after restart, `VerifyAsync()` checks a copy before use, and `Discard()` removes a copy after explicit user action. Active publications are excluded from discovery. Successful or safely rejected writes remove their copies; cleanup failures are reported and can leave a recovery record. Before admitting another output, the store removes recognized incomplete records left before metadata publication, while preserving active leases and unfamiliar contents. Retained recovery copies do not expire automatically. Keep them outside normal output locations and require Save As when opening them for editing. Provider writes cannot guarantee atomic replacement, rollback, or exclusion of concurrent writers.

## Review values in existing PDF form fields


`PreparePdfFormOcrAsync` captures an in-memory document and returns the shared
`PdfFormOcrReview`. It applies workflow input limits and the canonical OCR page,
provider, rendering and evidence budgets. Preparation does not accept values or
save a file:

```csharp
PdfDocument source = PdfDocument.Load("scanned-form.pdf");
var review = await new OfficeWorkflowRunner().PreparePdfFormOcrAsync(source, engine,
    new OfficeIMO.Pdf.Ocr.PdfOcrMergeOptions { Language = "eng", MaxPages = 20 },
    cancellationToken: cancellationToken);
// Present review.Proposals and RenderPage to the reviewer, then capture decisions.
var accepted = new Dictionary<OfficeIMO.Pdf.Ocr.PdfFormOcrProposal, PdfFormFieldValue>();
// Add only explicitly accepted, corrected values from this review.
PdfDocument filled = review.Apply(source, accepted, cancellationToken);
```

The host owns undo and publication. A changed source, invalid value, unsupported
script constraint or cancellation prevents application. Existing fields and
choice export/display mappings use the PDF owner's validation and appearances;
this workflow does not create fields. See [the form review contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf.Ocr/README.md#review-values-for-existing-form-fields)
for supported constraints and qualification limits.

## Review and apply PDF redactions


Searchable PDF generation uses `OfficeWorkflowRunner.MakePdfSearchableAsync` with a `PdfSearchableWorkflowRequest` and a caller-owned `IOcrEngine`:

```csharp
var result = await new OfficeWorkflowRunner().MakePdfSearchableAsync(new() {
    InputPath = "scan.pdf",
    OutputPath = "searchable.pdf",
    FileConflict = OfficeIMO.OfficeFileConflictPolicy.Fail,
    Ocr = new OfficeIMO.Pdf.Ocr.PdfOcrMergeOptions { Language = "en", Dpi = 150 }
}, engine, cancellationToken);
```

The runner captures a bounded input snapshot, adds searchable text through `OfficeIMO.Pdf.Ocr`, and reopens the staged PDF before publication. It verifies source contents and local physical identity after recognition, then applies `PublicationGuard` and the selected conflict policy. The request also accepts `InputStream` and `OutputStream` with the same provider consent and recovery requirements described above. Inspect `Status`, `OutputPath`, and `Recovery` before opening or retrying an output. `OutputBytes` retains the captured published size. The engine remains owned by the caller.

Set `ReviewAsync` to pause before creating the text layer. The callback receives a `PdfSearchableOcrReview` and returns eligible word instances selected from that review. The shared PDF owner rejects foreign, duplicate, and policy-rejected selections. The destination remains untouched while review is pending, cancellation prevents publication, and source identity is checked again after the decision. Without a callback, the runner uses all eligible words.

Use `RecognizeImageAsync` for standalone images. It reads the image through `OfficeIMO.Reader.Image`, executes the selected engine through `OfficeIMO.Reader.Ocr`, and saves UTF-8 text. Its optional review callback receives the original image, recognition evidence, and recognized text, and returns the text to save:

```csharp
var result = await runner.RecognizeImageAsync(new ImageOcrWorkflowRequest {
    InputPath = "invoice.png",
    OutputPath = "invoice.txt",
    Ocr = new OfficeIMO.Reader.OfficeDocumentOcrExecutionOptions { Language = "eng" },
    ReviewAsync = (review, token) => Task.FromResult(review.Text)
}, engine, cancellationToken);
```

The callback can present a preview and accept corrections. Until it returns, the destination is untouched. Empty recognition remains visible in diagnostics; failed or skipped recognition does not publish a partial text file. Corrected text is bounded by `Limits.MaxOutputBytes`, reopened before publication, and protected by the same source identity, conflict, provider consent, and recovery contracts as PDF output.

`RunOcrSessionAsync` accepts an ordered collection of `OfficeOcrSessionRequest` items containing either request type. It snapshots request settings, uses one caller-owned engine sequentially, and protects every selected source from every output. Each item has a unique caller id and a distinct output destination. Progress and terminal result callbacks let a host show completed outputs while later items await review. Cancellation retains completed outputs and returns cancelled outcomes for unstarted items. A retry should contain only the explicitly selected failed or cancelled items; an `Unconfirmed` result stops the remaining items and requires checking the destination and recovery copy first. Pass previously completed output locations through `protectedOutputPaths` when retrying a subset, including when a provider resolves a different destination during publication. Also pass every retained session source as an `OfficeWorkflowProtectedSource` through `protectedInputs`, including its provider stream access. This preserves original inputs of completed items while retrying or adding work.

Redaction uses a separate versioned plan/review/apply contract. Planning produces privacy-safe candidate identifiers and geometry. Application re-plans the exact source and recipe, requires every current candidate to be explicitly approved or rejected, applies only approved candidates, and publishes only after native and configured OCR verification succeeds.

```csharp
var recipe = new PdfRedactionRecipe();
recipe.Rules.Add(new PdfRedactionRule {
    Name = "account-number",
    Kind = PdfRedactionRuleKind.Literal,
    Value = "Account: 123-45-6789",
    ContentScope = PdfRedactionContentScope.TextAndUnderlay,
    AppearanceMode = PdfRedactionAppearanceMode.QuantizedWidth
});

var runner = new OfficeWorkflowRunner();
PdfRedactionWorkflowResult plan = await runner.RunRedactionAsync(
    new PdfRedactionWorkflowRequest {
        Mode = PdfRedactionWorkflowMode.PlanOnly,
        InputPath = "contract.pdf",
        EvidencePath = "contract.plan.json",
        Recipe = recipe
    });

var decisions = new PdfRedactionDecisionManifest {
    SourceSha256 = plan.SourceSha256,
    RecipeSha256 = plan.RecipeSha256,
    ApprovedCandidateIds = plan.Candidates.Select(candidate => candidate.Id).ToList()
};

PdfRedactionWorkflowResult applied = await runner.RunRedactionAsync(
    new PdfRedactionWorkflowRequest {
        Mode = PdfRedactionWorkflowMode.ApplyAndVerify,
        InputPath = "contract.pdf",
        OutputPath = "contract-redacted.pdf",
        EvidencePath = "contract-redacted.evidence.json",
        Recipe = recipe,
        Decisions = decisions
    });
```

Rule and explicit-region names are stable, non-sensitive evidence identifiers. `ContentScope` decides whether a reviewed area removes only text or also intersecting underlay content. `AppearanceMode` independently controls the privacy of the visible mark: exact, nearby-merged, quantized-width, or full-line. Recipe, decision, and batch JSON reject unknown members so misspelled policy fields cannot silently fall back to defaults.

Literal and regex rules can set `TextSelection = PdfRedactionTextSelection.MatchedGlyphs`
with `DetectionMode = PdfRedactionDetectionMode.NativeOnly` to remove the matched
encoded glyphs while retaining neighbouring text. Use `ContentScope = TextOnly`
to retain artwork beneath the text. JSON recipes use `"textSelection": "MatchedGlyphs"`.
Ambiguous mappings, partial ligatures, and intersections with unselected glyphs
block planning; an unsupported glyph rewrite blocks application before publication.
The default `LogicalBlocks` policy continues to select complete matching blocks.
Changing the selection policy requires a fresh review decision manifest.

The schemas are `officeimo.pdf.redaction.recipe.v1`, `officeimo.pdf.redaction.plan.v1`, `officeimo.pdf.redaction.decisions.v1`, `officeimo.pdf.redaction.result.v1`, `officeimo.pdf.redaction.batch-request.v1`, and `officeimo.pdf.redaction.batch.v1`. Persisted `PdfRedactionWorkflowRecord` JSON omits matched text, extracted text, passwords, OCR payloads, provider options, host paths, and caller request identifiers. The in-memory operational result still carries paths and request correlation for host UX. Evidence retains rule names, policies, hashes, counts, complete atomic candidate geometry, stable issue codes, one-way SHA-256 fingerprints of provider/model/language values, and OCR confidence. Raw provider-returned metadata is never persisted, so document text or credentials cannot become evidence metadata even when they contain only identifier characters. Encrypted input requires an explicit reject, decrypt, or decrypt-and-reencrypt policy with runtime-only owner credentials. Zero-area verification of a re-encrypted output also requires the trusted output SHA-256 from prior apply evidence.

Signed input uses an explicit `SignaturePolicy`. The default rejects it. `CreateUnsignedDerivative` removes invalidated signature structures through a full rewrite before planning and records source/output signature counts; `CreateAndSignDerivative` additionally requires a runtime `IPdfExternalSigner` and can cryptographically validate the new signature through an optional `IPdfSignatureCryptographyProvider`. The output is always a separate artifact. Runtime `ExternalValidators` accept `IPdfRedactionCancellationAwareExternalValidator` implementations that bind independent parser, renderer, or forensic checks to the final bytes; their names are retained in evidence, cancellation stops the workflow before publication, and any rejection prevents publication.

Single-item evidence, per-output bytes, batch items, concurrency, and aggregate prepared output/evidence bytes have independent limits. Batch preparation reserves each in-flight item's configured worst-case size and fails before publication when the aggregate ceiling cannot be honored; successful items are reclassified as unpublished if any sibling fails.

The file-set overload deterministically selects PDFs and mirrors their relative directories into separate output, evidence, and decision roots:

```csharp
PdfRedactionBatchResult batch = await runner.RunRedactionBatchAsync(
    new PdfRedactionBatchRequest {
        Mode = PdfRedactionWorkflowMode.PlanOnly,
        InputRoot = "incoming",
        EvidenceRoot = "review-evidence",
        ManifestPath = "review-evidence/batch.json",
        Recipe = recipe,
        PublicationPolicy = PdfRedactionBatchPublicationPolicy.AtomicAll
    });
```

`RunRedactionBatchAsync` prepares every bounded item before atomic publication with configurable concurrency, stages every file beside its destination, and rolls back already published files if an ordinary publication failure occurs. `ContinuePerItem` instead publishes successful items independently and records failures in the consolidated manifest. Batch destinations must be portable-case unique, remain physically outside the input root, and use one fail-or-replace conflict policy. Recursive discovery does not follow reparse points, and explicit linked inputs must still resolve beneath the physical input root. This is an in-process publication transaction, not a filesystem-wide crash transaction.

## Inspect and remove provenance


The provenance workflow keeps format logic in its owning package. `OfficeIMO.Word`, `OfficeIMO.Excel`, `OfficeIMO.PowerPoint`, `OfficeIMO.Visio`, `OfficeIMO.OpenDocument`, `OfficeIMO.Epub`, `OfficeIMO.Pdf`, `OfficeIMO.Html`, and `OfficeIMO.Markdown` handle their formats; `OfficeIMO.Core` handles supported images and structured text. Consumers can discover the exact extension, structural format, owner, operation, memory-only, and browser contract through `OfficeProvenanceWorkflowCatalog.All`, `ToJson()`, or `ToMarkdown()`.

The workflow requires a registered extension and matching structural format. It does not infer ownership for unknown extensions or generic containers. Applications that already own such a format context can call the lower-level `OfficeProvenanceInspector` API directly for signature-based inspection.

```csharp
using OfficeIMO;
using OfficeIMO.Workflows;

var runner = new OfficeWorkflowRunner();

OfficeProvenanceWorkflowResult inspection = await runner.RunProvenanceAsync(
    new OfficeProvenanceWorkflowRequest {
        Operation = OfficeProvenanceWorkflowOperation.Inspect,
        InputPath = "report.docx"
    });

OfficeProvenanceWorkflowResult removal = await runner.RunProvenanceAsync(
    new OfficeProvenanceWorkflowRequest {
        Operation = OfficeProvenanceWorkflowOperation.Remove,
        InputPath = "report.docx",
        OutputPath = "report.cleaned.docx",
        ExpectedInputSha256 = inspection.InputSha256,
        FileConflict = OfficeFileConflictPolicy.Fail
    });
```

`Assess` combines the owner-specific structural report with exact Unicode findings and optional `IOfficeProvenanceVerifier` / `IOfficeProvenanceSignalDetector` services supplied to the runner. It preserves each provider's result and does not infer a universal authorship verdict.

Removal is strict by default. It removes only selected, structurally valid carriers and blocks a package-signature-invalidating save unless the caller explicitly selects `OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures`. The output is written to a sibling staging file, reopened through the same format owner, checked against the removal report, and only then published under the requested conflict policy. Generic ZIP packages and renamed package subtypes are rejected because the workflow has no matching registered format owner for them.

`OfficeProvenanceReportSerializer.Serialize(result)` produces the same `officeimo.provenance.result.v2` document used by the CLI, Studio report export, and browser provenance download. `SerializeBatch(results)` uses `officeimo.provenance.batch.v2`. Reports retain structured evidence and diagnostics, string enum values, coverage notes, input/output SHA-256 hashes, and explicit check states. Assessment reports distinguish disabled or unsupported Unicode inspection from a completed empty report and distinguish an absent provider from verification that ran.

Each evidence item can include an optional `manifest` with the decoded active claim's generator, title, format, recorded actions, ingredients, certificate subject and issuer, AI source declaration, and total manifest count. The summary includes only assertions referenced by that claim and is bounded to 64 actions and 32 ingredients. Inspection, assessment, before/after removal and batch reports use the same projection, including credentials in supported package entries. Recorded certificate names and declarations remain separate from cryptographic verification and trust checks; earlier manifests are counted but not expanded.

Pass `ExpectedInputSha256` from a reviewed result when a later action must use the same source bytes. The runner compares the immutable input snapshot before any mutation. `PublicationGuard` applies the host's live ownership check to each final destination; Fail/Replace reject an owned path and Rename skips it.

`OfficeProvenanceAudit.RunAsync(new OfficeProvenanceAuditRequest { Inputs = ["documents"], Include = ["*.html"], MaxItems = 1000 })` discovers and assesses a bounded set without modifying it. Discovery is recursive by default, excludes symbolic links and common generated/VCS directories, and fails on an empty selection or exceeded bounds. Explicit files retain ordinary workflow errors. `OfficeProvenanceAudit.HasFindings(result, carriers: false, dangerousText: true)` evaluates an evidence policy; callers must handle execution failures separately. `OfficeProvenanceSarif.Serialize(results)` exports the same evidence and failures as SARIF 2.1.0.

Use `RunProvenanceBatchAsync` for bounded sequential batches. Sequential execution keeps parser and provider resource use predictable, while per-request progress includes an overall batch fraction.


For a memory-only host, `OfficeProvenanceBufferWorkflow.Inspect(bytes, fileName, options)` and `Remove(bytes, fileName, removalOptions)` use the same catalog and format owners without opening paths or following remote references. Read the qualified extensions from `OfficeProvenanceWorkflowCatalog.MemoryOnlyExtensions`; the current families are JPEG, PNG, WebP, AVIF, HEIC, PDF, DOCX, XLSX, and PPTX. Removal returns a separate result and re-inspects its bytes before returning. Specify limits appropriate to the host; a browser should use tighter limits than a local batch runner.

```csharp
var inspection = OfficeProvenanceBufferWorkflow.Inspect(inputBytes, "report.docx");
var result = OfficeProvenanceBufferWorkflow.Remove(inputBytes, "report.docx");
byte[] cleanedCopy = result.ToBytes();
// Inspect result.After and result.Changes before presenting the copy to the user.
```

For memory-only report export, pass the inspected bytes and report to `OfficeProvenanceReportSerializer.FromBuffer(fileName, bytes, inspection, removal)` and serialize the returned result. These factories do not read paths or verify cryptographic authenticity.

`OfficeTextIntegrityReview` in Core owns source-bound text selections and encoding-preserving export. `OfficeTextIntegrityReportSerializer.Serialize(review, review.Text, fileName, selectedIndices)` exports exact findings, selected occurrence indices, UTF-16 offset units, source hashes, encoding/BOM information, and the selected-copy digest. It does not include the full source text.
