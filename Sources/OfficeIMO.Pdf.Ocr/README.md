# OfficeIMO.Pdf.Ocr - OCR and searchable PDF integration

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Pdf.Ocr)](https://www.nuget.org/packages/OfficeIMO.Pdf.Ocr)

`OfficeIMO.Pdf.Ocr` connects any `OfficeIMO.Ocr.IOcrEngine` to standalone image recognition, first-party PDF page rendering, native-text overlap filtering, logical reconstruction, and searchable PDF output. OCR is optional and is not part of the base `OfficeIMO.Pdf` dependency graph.

## Install

Install the PDF integration and one provider. For Tesseract:

```powershell
dotnet add package OfficeIMO
dotnet add package OfficeIMO.Pdf.Ocr
dotnet add package OfficeIMO.Ocr.Tesseract
```

Tesseract itself remains a separately installed host dependency. A custom or hosted provider only needs the `OfficeIMO.Ocr` contract.

## Convert an image into editable content

Recognize a captured image once, review the evidence, and pass its logical document to the existing format adapters. Image recognition uses the original pixel resolution; `Dpi` controls review rendering and does not resample the provider input. Missing density metadata uses the image owner's physical-size fallback. Embedded orientation is normalized through the same image composition owner.

```csharp
using OfficeIMO;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Ocr.Tesseract;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.Pdf.Word;

var session = await TesseractOcr.CreateSessionAsync();
var image = PdfImageDocumentSource.FromFile("ledger.png");
PdfSearchableOcrReview review = await image.PrepareSearchableOcrAsync(session.Engine);
PdfOcrMergeResult recognized = review.Ocr.RequireAcceptedOcrContent();

// Inspect recognized.Document.Tables and recognized.Pages before confirming the header row.
recognized.SaveAsExcel("ledger.xlsx",
    new PdfExcelExportOptions { HeaderRow = PdfExcelHeaderRow.FirstRow });
recognized.SaveAsWord("ledger.docx",
    new PdfWordExportOptions { ImageImport = PdfWordImageImport.None });
review.ApplyAll().Document.Save("ledger-searchable.pdf");
string json = recognized.Document.ExportStructured(PdfStructuredExportFormat.Json);
```

The `OfficeIMO` front door owns the recognized-content conversion forms and includes the PDF reconstruction adapters. `ReadWithOcrAsync` returns the recognition result directly; `MakeSearchableAsync` creates an in-memory searchable PDF. Null recognition options enable geometry-based layout reconstruction. When supplying `PdfOcrMergeOptions`, set `ReconstructLayout = true` to request that behavior explicitly.

The image source is a private snapshot. Source files and caller-owned bytes are unchanged, and several exports can reuse the same recognition. Animated and multi-page containers are rejected instead of silently discarding frames. Source bytes, decoded pixels, recognition artifacts, provider execution and cancellation use the existing OCR limits. Nonrecoverable provider errors fail recognition; recoverable diagnostics and confidence exclusions remain in `Pages`. A result with no accepted words can be inspected, but `RequireAcceptedOcrContent()` rejects it for content export.

Excel contains detected tables only. Headers require structural evidence or caller confirmation; the default preserves every row and does not guess column names. Markdown follows canonical reading order and emits detected tables once. JSON retains positioned lines and adds canonical page text and detected table rows. OCR cannot recover hidden formulas, original workbook structure, or content absent from the pixels. Review typed values, missing words and table boundaries before using an export. The independently labelled English ledger and column fixtures exercise recognition geometry, density metadata, saved Excel cell types, Word tables and searchable PDF readback; broader photo, handwriting and complex-table accuracy is not established by those fixtures.

## Review values for existing form fields

`PrepareFormOcrAsync` matches recognized words to visible existing text and choice widgets. It captures the source bytes and original page geometry and returns proposals without filling, adding a searchable layer, creating fields or saving a file. Low-confidence words, conflicting widget assignments and rejected fields remain visible in the review evidence.

Repeated or overlapping selections recognize each physical page once, in its first selected order, without changing caller options. Cancellation and the provider deadline request that work stop; preparation waits for started provider calls and cancellation callbacks to settle. A provider that ignores cancellation can delay completion indefinitely. This keeps a host's operation and execution admission attached to actual cleanup.

```csharp
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

static async Task<PdfDocument> FillReviewedValueAsync(
    PdfDocument source, IOcrEngine engine, string fieldName, string reviewedValue) {
    PdfFormOcrReview review = await source.PrepareFormOcrAsync(engine);
    PdfFormOcrProposal proposal = review.Proposals.Single(item => item.Field.Name == fieldName);
    // Supply this value only after a person checks review.RenderPage(...), evidence and constraints.
    var accepted = new Dictionary<PdfFormOcrProposal, PdfFormFieldValue> {
        [proposal] = PdfFormFieldValue.From(reviewedValue)
    };
    return review.Apply(source, accepted);
}
```

The accepted dictionary is the explicit human decision boundary. Empty acceptance returns an unchanged source copy; foreign proposals, changed source bytes, invalid corrections and cancellation fail without publication. Hosts must also check their document revision before applying and use their usual guarded save-copy workflow. Studio applies accepted values as one undoable workspace edit; saving remains a separate action.

When the canonical mutation plan requires an append-only fill, the result retains the original byte prefix and writes updated normal appearance streams with `NeedAppearances` disabled. Readers can display the saved values without generating replacement appearances themselves.

Field metadata validation owns read-only, text length/comb, choice export/display mapping and numeric review constraints. The inert numeric profile recognizes only complete `AFNumber_Keystroke`/`AFNumber_Format` calls with zero negative/currency styles and empty currency, and `AFRange_Validate` with literal limits. Decimal precision must be 0–15 and separator styles 0–3. Accepted numeric values must use that recovered notation and stay within its precision/range; this review policy does not emulate Acrobat's rounding or formatting. Extra script statements, unreadable scripts, unsupported currency/negative profiles and other helpers are rejected without execution. Buttons and signatures stay in the manual form/signing workflows.

Native-overlap words are useful form evidence even when excluded from searchable-layer creation. Original provider confidence and transformed geometry remain attached to every matched word. Word-to-widget comparison and correction character budgets are bounded. OCR inside widget rectangles does not infer values from labels elsewhere on the page or prove handwriting accuracy.

## Read scanned and mixed PDFs

```csharp
using OfficeIMO.Ocr.Tesseract;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

var engine = TesseractOcrEngine.CreateDefault();
PdfDocument pdf = PdfDocument.Load("mixed-report.pdf");

PdfOcrMergeResult result = await pdf.ReadWithOcrAsync(
    engine,
    new PdfOcrMergeOptions {
        Language = "eng+pol",
        Dpi = 180,
        MaxConcurrentPages = 2,
        MinConfidence = 0.75,
        ReadOptions = new PdfLoadOptions {
            LayoutOptions = new PdfTextLayoutOptions {
                ReadingDirection = PdfReadingDirection.Auto
            }
        }
    });

Console.WriteLine(result.Document.Text);
Console.WriteLine($"Accepted OCR words: {result.AcceptedWordCount}");
```

Every selected page is rendered to a bounded raster request. Until `Dpi` is set, a page that is filled by a scan is rendered in the resolution of the scan, from 150 DPI up to the pixels of an A4 page at 300 DPI, and other pages at 150 DPI. A value you set is used as it is. Pixel, point, and normalized provider coordinates are projected into the page's cropped and rotated visual point space. Low-confidence spans and spans overlapping readable native text are rejected before OCR evidence enters the same language-neutral reading-order, region, list, paragraph, heading, and table pipeline as native positioned text. Native text without a mapping to characters, as in some old text layers, does not hide recognized words.

Page diagnostics count the words that were left out for low confidence (`ocr-low-confidence`). A page that is too dense for the overlap check or the layout analysis keeps its recognized words and reports `ocr-overlap-limit` or `ocr-layout-limit`.

`NativeDocument` retains the native-only parse. `Document` is the canonical native-plus-OCR parse and can be passed directly to the existing PDF-to-Word, Excel, PowerPoint, HTML, RTF, or OpenDocument adapters. Page results retain accepted words, provider/model/language evidence, rejections, and diagnostics.

## Reconstruct columns and mixed-direction text

Provider line hierarchy and logical sequence are preserved by default. If a provider joins two columns into one line or supplies an unsuitable page order, enable geometry-based reconstruction:

```csharp
PdfOcrMergeResult reconstructed = await pdf.ReadWithOcrAsync(engine,
    new PdfOcrMergeOptions {
        ReconstructLayout = true,
        Language = "heb+ara+eng",
        ReadOptions = new PdfLoadOptions {
            LayoutOptions = new PdfTextLayoutOptions {
                ReadingDirection = PdfReadingDirection.RightToLeft
            }
        }
    });
```

The shared PDF stages rebuild OCR lines, columns, and aligned tables from accepted words. Lines reported by the provider are the starting point and are split only at column gaps. Without line identifiers, lines follow the lean of the page. Mixed-direction fragments use the same logical-order resolver as native text. Dominant quarter-turn layouts are analyzed in a corrected reading frame; returned words, selection rectangles, and table bounds use the original page geometry. Explicit direction is useful for ambiguous pages; `Auto` remains the default.

Reconstruction does not repair recognition errors or infer a figure from its caption vocabulary. A full-page scan can retain caption text without exposing a separate figure region or classified caption. Searchable output preserves the visible scan and supports subsequent line and table reconstruction from its invisible selection boxes. See the [multilingual layout corpus](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/MultilingualLayout/README.md) and [English layout qualification](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/EnglishLayout/README.md) for measured coverage and limits.

## Prepare uneven or rotated scans

Pages that lean by about 1 to 15 degrees, lie on their side or are upside down are straightened for the provider when their lines of text show it clearly. The PDF stays as it is and words keep their places on the original page. `PdfOcrPageMergeResult.ScanProcessing` holds the applied correction, and an `ocr-image-straightened` diagnostic states it. A page is turned only by a provider that detects orientation, which takes one or two extra calls for that page. Set `StraightenScans = false` to send pages as they are. `ScanProcessing` and `Perspective` replace this step with your own settings.

Further scan cleanup is opt-in and uses the shared `OfficeIMO.Core` image processor. It changes the raster sent to OCR; the source PDF and its visible scans are preserved.

```csharp
using OfficeIMO.Drawing;

PdfSearchableOcrReview review = await pdf.PrepareSearchableOcrAsync(engine,
    new PdfOcrMergeOptions {
        Dpi = 300,
        DetectOrientation = true,
        MinOrientationConfidence = 0.2,
        ScanProcessing = new OfficeScanProcessingOptions {
            Deskew = true,
            NormalizeBackground = true,
            ColorMode = OfficeScanColorMode.Grayscale,
            MaxDimension = 3000,
            MaxWorkingBytes = 256L * 1024 * 1024
        }
    });

foreach (PdfOcrPageMergeResult page in review.Ocr.Pages) {
    Console.WriteLine($"Page {page.PageNumber}: deskew {page.ScanProcessing?.AppliedDeskewDegrees}");
}
PdfSearchableOcrResult searchable = review.ApplyAll();
```

`DetectOrientation` asks for the orientation of every page before recognition. It uses the provider's optional orientation capability and the same timeout, cancellation, and concurrency gate as recognition. Missing or low-confidence evidence retains the source orientation and produces a diagnostic. Tesseract needs its `osd` trained data. Deskew corrects up to 15 degrees; a page that seems to lean but was not corrected gets an `ocr-skew-uncorrected` diagnostic. An explicit `ClockwiseQuarterTurns` value can supply a caller-reviewed correction; it combines with any accepted provider correction.

To correct the PDF's saved page orientation, prepare a separate whole-page review. Detection leaves the PDF unchanged. Each proposal carries the original effective rotation, a clockwise correction, provider-specific confidence, and bounded diagnostics. Open its before/after preview and choose which proposals to accept:

```csharp
PdfPageOrientationReview orientation = await document.PrepareOrientationReviewAsync(
    engine, new PdfOcrMergeOptions { Dpi = 150 });
PdfPageOrientationProposal proposal = orientation.Pages[0];
PdfScanPreview preview = await orientation.PreviewAsync(proposal);
// Show preview.GetSourcePng() and preview.GetPreparedPng(), then collect explicit choices.
PdfDocument corrected = orientation.ApplyResult(document, acceptedProposals).RequireValue();
```

No proposal is automatically selected. `IsRecommended` applies the requested confidence threshold; a reviewer can still accept valid lower-confidence evidence. Missing or invalid evidence and zero corrections cannot be applied. Accepted corrections use one atomic relative-rotation batch and retain the PDF engine's signature, certification, and encryption rules. The reviewed source bytes must still match the current document; repeat detection after any change. The preview uses bounded scan processing and fails explicitly when it cannot render the correction within its pixel or working-memory budget; lower `Dpi` for very large pages. Review supports selected whole pages without region crops, perspective correction, or scan preprocessing. It does not infer arbitrary-angle deskew or mutate native page content.

Deskew searches a bounded range of small angles; `StraightenDegrees` supplies a manual correction from -15 to 15 degrees. Background normalization estimates local paper brightness. `BlackPoint`, `WhitePoint`, and `Gamma` adjust tonal levels before optional bilevel conversion. Downsampling never enlarges a scan. Blank-page detection reports a suggestion and keeps the page. Curved-page dewarping remains unsupported.

`ScanProcessing` reports applied and skipped operations, buffer estimates, and forward/inverse pixel transforms. Its pixel, buffer, and analysis-work limits reject optional cleanup with an `ocr-scan-limit` diagnostic and retain the original OCR raster; cancellation still propagates. Buffer accounting covers the managed image operation, while encoded PDF/raster and provider-process limits remain separate. `PdfRecognizedWord.Geometry` retains all four corners on the original page, so the invisible text layer follows the original scan's angle after deskew or a quarter-turn. `X`, `Y`, `Width`, and `Height` remain its enclosing visual bounds.

### Review a region and perspective correction

`Regions` accepts one normalized rectangle per page. A nonempty list sends only those pages and pixels to the OCR provider. Region pages must also belong to `ReadOptions.PageSelector` when supplied. `Perspective` specifies four normalized corners relative to the region, or to the full page when no region is selected. Preparation crops first, corrects perspective next, and applies affine scan cleanup last.

```csharp
var options = new PdfOcrMergeOptions {
    Regions = new[] { new PdfOcrPageRegion(1, 0.1, 0.1, 0.8, 0.7) },
    Perspective = new OfficeScanPerspectiveOptions {
        TopLeft = new(0.02, 0.04), TopRight = new(0.98, 0),
        BottomRight = new(1, 1), BottomLeft = new(0, 0.96)
    },
    ScanProcessing = new OfficeScanProcessingOptions {
        Deskew = false, StraightenDegrees = 2, Gamma = 1.1
    }
};
PdfScanPreview preview = await document.PreviewScanAsync(1, options);
byte[] originalPreview = preview.GetSourcePng();
byte[] preparedPreview = preview.GetPreparedPng();
PdfSearchableOcrReview review = await document.PrepareSearchableOcrAsync(engine, options);
```

Preview uses the same preparation code without calling an OCR provider. OCR geometry maps back through all transforms to the original visible page. `preview.CreateImagePdf()` instead creates a separate raster-only PDF of the prepared pixels: native text, forms, links, signatures, and attachments are omitted. Invalid region or perspective settings stop preparation; they do not silently select a different area. `ScanProcessing` describes the affine cleanup relative to the prepared region; its matrix alone does not describe the earlier crop and perspective mapping.

## Discover scanned redaction candidates

Use the same OCR geometry and native-overlap owner to map literal or bounded-regex matches into PDF user-space areas:

```csharp
var search = new PdfRedactionSearchOptions()
    .AddLiteral("Account Secret")
    .AddRegex(@"\b\d{3}-\d{2}-\d{4}\b");

PdfOcrRedactionSearchResult candidates = await pdf
    .SearchRedactionCandidatesWithOcrAsync(engine, search);

foreach (PdfOcrRedactionCandidate candidate in candidates.Candidates) {
    Console.WriteLine($"Page {candidate.Area.PageNumber}: {candidate.Criterion}, confidence {candidate.MinimumConfidence:0.00}");
}
```

Candidate results intentionally omit recognized matched text. They retain the criterion index, geometry, minimum confidence, and provider/model/language evidence needed by a review workflow. Literal and regex search is isolated to provider-declared lines, with bounded geometric line inference only when hierarchy identifiers are unavailable, so candidates are not assembled across unrelated lines or columns. `OfficeIMO.Workflows` can combine these candidates with native matches, persist source-bound decisions, re-run the same provider after destructive application, and publish privacy-safe evidence.

## Add a searchable text layer

```csharp
PdfSearchableOcrResult searchable = await pdf.MakeSearchableAsync(engine);
await searchable.Document.SaveAsync("mixed-report-searchable.pdf");

Console.WriteLine($"Modified pages: {string.Join(", ", searchable.ModifiedPages)}");
Console.WriteLine($"Added words: {searchable.AddedWordCount}");
```

Only pages with accepted OCR words are rewritten. The invisible text layer follows the canonical semantic order. `WrittenWords` records what entered the layer, while `Ocr` retains recognition evidence. Signed or otherwise rewrite-sensitive documents remain subject to the base PDF mutation and preservation rules.

## Review before creating the layer

`PrepareSearchableOcrAsync` captures the source and recognizes its selected pages without changing or saving the PDF. A review interface can display `Ocr.Pages`, including `WordEvidence` for accepted words, low-confidence words, and native-text overlaps. `RenderPage` previews the same source snapshot; `GetPageSize` and word geometry use cropped, rotated visual PDF points.

```csharp
PdfSearchableOcrReview review = await pdf.PrepareSearchableOcrAsync(engine);

// Replace this confidence selection with the eligible word instances chosen in a review interface.
var selected = review.Ocr.Pages.SelectMany(page => page.Words)
    .Where(word => word.Confidence >= 0.90).ToArray();
// Text extraction uses logical reading order and does not create or modify a PDF.
string recognizedText = review.ExtractText(selected);
PdfSearchableOcrResult reviewed = review.Apply(selected);
await reviewed.Document.SaveAsync("reviewed-searchable.pdf");
```

Selections may exclude eligible words but cannot inject words from another review or override a rejection. To change the confidence or overlap policy, prepare a new review with new options. Low-confidence words are rejected before overlap evaluation; invalid geometry remains a diagnostic rather than a selectable word. An empty selection produces an unchanged source copy. `AddedWordCount` and `WrittenWords` describe the actual layer after review exclusions.

`PdfOcrMergeOptions` bounds provider-call duration, rendered pixels, selected pages, inspected spans, accepted OCR words and characters, aggregate raw hierarchy identifiers, provider metadata and diagnostics, native-overlap comparisons, and merged text. Calls use one shared `OcrEngineExecution` per document, so identity and capabilities are stable across pages and the same non-concurrent engine instance cannot overlap across PDF, Reader, or a future integration. Language is provider configuration only; it is never used to infer captions, lists, paragraphs, tables, or continuations.

Use `ApplyCorrections` to correct recognized text after reviewing the page. Include only the eligible words to write, paired with their final text:

```csharp
var corrections = review.Ocr.Pages.SelectMany(page => page.Words)
    .ToDictionary(word => word, word => word.Text);
PdfRecognizedWord selectedWord = review.Ocr.Pages[0].Words[0];
corrections[selectedWord] = "Corrected text";
string correctedText = review.ExtractText(corrections);
PdfSearchableOcrResult corrected = review.ApplyCorrections(corrections);
await corrected.Document.SaveAsync("corrected-searchable.pdf");
```

Corrections preserve the selected word's geometry and reading order. `WrittenWords` contains the replacement text, `CorrectedWordCount` counts changed words, and `Ocr` retains the original provider text and confidence. Replacement text must be nonempty and fit the per-page OCR character budget. The dictionary overload of `ExtractText` uses the same validated corrections without modifying the PDF. `ProviderDiagnostics` retains each page's immutable provider severity and recoverability alongside display diagnostics.

## Scan rendering and execution limits

CCITT Group 3 and Group 4 scans use the managed decoder. Packed 1-, 2-, and 4-bit DeviceGray samples pass through the existing decode-array, color, and mask handling. Fax decoding requires a declared row count or image height; uncompressed fax extension mode and damaged-row recovery are outside the supported contract.

When some pages cannot be recognized, the others are still processed and `PdfOcrIncompleteException` is thrown at the end. Its `Result` holds the recognized pages, `FailedPages` says why each of the others is missing, and `SearchableReview` can still write a searchable PDF. Three failures in a row stop further calls to the engine. `MaxPages` is 10,000 by default and is checked before the first page.

JPEG 2000 (`JPXDecode`) and JBIG2 scans use the managed decoders, so no codec runtime is needed. JPEG 2000 alpha is applied only when `SMaskInData` is 1 or 2, as PDF requires. `PdfOcrMergeOptions.ImageCodec` remains a fallback for raster formats the managed decoders reject. A malformed or over-limit scan causes rendering to fail before that page is sent to OCR.

`Pages[i].Diagnostics` includes render warnings as well as provider and normalization diagnostics. Inspect these before treating a result as complete: font substitution and unsupported drawing features can affect recognition even when a page renders.

`MaxConcurrentPages` defaults to one. Raise it to overlap page requests for providers that declare concurrent-request support. Non-concurrent providers remain serialized, and result pages retain the requested order. Parsing and rendering use one producer; only a bounded number of provider requests are retained. `MaxRenderedBytesPerPage` defaults to 64 MiB and limits each encoded PNG. Rendered pages are released as requests complete rather than accumulated for the whole document.

## Targets and dependency footprint

- Targets: `netstandard2.0`, `net10.0` (`net472` is also included on Windows builds).
- OfficeIMO dependencies: `OfficeIMO.Core`, `OfficeIMO.Ocr`, and `OfficeIMO.Pdf`.
- Not dependencies: Reader, Tesseract, process execution, cloud SDKs, or native OCR runtimes.
- License: MIT.

See the [OfficeIMO.Pdf README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Pdf/README.md) for native reading and document operations.
