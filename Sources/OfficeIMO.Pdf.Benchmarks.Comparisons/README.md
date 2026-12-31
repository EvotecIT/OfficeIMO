# OfficeIMO PDF library comparisons

This opt-in project measures complete, validated PDF workflows. It is deliberately outside `OfficeIMO.slnx`: QuestPDF, PeachPDF, PdfPecker, PDFsharp/MigraDoc, PdfPig, Tabula, iText, pdfHTML, miPDFlib, HtmlTinkerX, and Chromium are benchmark tools, not OfficeIMO runtime dependencies. Public QuestPDF evidence is pinned to **QuestPDF 2026.5.0**, the last release with the embedded Community MIT License; that exact version is recorded in every result and displayed beside QuestPDF on the benchmark page.

This project references copyleft packages (iText under AGPL-3.0, KillerPdf.Engine under MPL-2.0) for measurement only; it is never packaged or distributed.

## Workload matrix

| Scale | Real-world shape | Pages | Rows per page | Narrative paragraphs per page |
| --- | --- | ---: | ---: | ---: |
| Easy | Invoice or short status report | 1 | 8 | 1 |
| Medium | Monthly operational report | 20 | 12 | 2 |
| High | Annual audit archive | 100 | 12 | 3 |

Each page contains a heading, narrative text, and a four-column account/status table. The data is deterministic and created before measurement when it is an input. Every generated result must have a PDF header, the exact expected page count, and every required narrative and table row before its lane is accepted. Table validation treats numerically equivalent cells such as `1074.50` and `1074.5` as the same value while continuing to require exact text in non-numeric cells.

The benchmark families intentionally answer different questions:

- `PdfNativeOperationsBenchmarks`: OfficeIMO reads, selects, merges, and splits independently generated iText and MigraDoc inputs. Each source has 100 pages with four table rows and one narrative paragraph per page. Selection preserves a descending 25-page selection; merge combines 25 four-page documents. `Split` and `SplitSelections` both emit 100 single-page PDFs, with the latter exercising the compound selection API. Setup independently validates all input and output pages before timing. This lane compares OfficeIMO revisions and does not time the input producers.
- `PdfAnalysisScalingBenchmarks`: OfficeIMO loads and analyzes 5-, 6-, 50-, and 500-page documents, both plain and with page labels, XMP metadata, and viewer preferences. Each measured operation returns the complete consolidated health, capability, optimization, signature, and append-only analysis report from `PdfDocument.Analyze()`. Setup verifies that each input is readable, rewrite-safe, and has the expected page count and catalog features. This is an OfficeIMO revision-to-revision scaling check, not a third-party comparison. The workload replaces isolated preflight; previous isolated-preflight timings are not comparable.
- `PdfCatalogPageOperationScalingBenchmarks`: OfficeIMO splits every page and extracts a reversed, non-contiguous selection from 5-, 6-, 50-, and 500-page documents with no catalog features, one page-label range, a distinct range for every page, or a bookmark on every page. Setup reopens the outputs and checks page order, content markers, and applicable page labels or named destinations. This OfficeIMO-only lane exposes page-count and catalog-feature costs that the standard/dense comparison matrix does not exercise.
- `PdfMergeApiScalingBenchmarks`: OfficeIMO merges the same two validated sources through `MergeBytes`, `Append(byte[])`, and `Append(PdfDocument)` at 5, 6, 50, and 500 pages per source. Setup checks every output page and marker. This lane compares OfficeIMO API paths with each other; the three-engine `PdfMergeBenchmarks` remains the library comparison.
- `PdfPageImportScalingBenchmarks` and `PdfPageImportSourceScalingBenchmarks`: public page import inserts a one-page source at the start, middle, or end of 5-, 6-, 50-, and 500-page targets, then appends all pages from 5-, 6-, 50-, and 500-page sources to a two-page target. Setup validates every output page and its order. These lanes compare OfficeIMO revisions and expose target-size and source-size scaling separately.
- `PdfGenerationBenchmarks`: OfficeIMO, QuestPDF 2026.5.0, MigraDoc/PDFsharp, and iText generate the same structured report from the same logical model. QuestPDF lays out and draws through native Skia, so this suite records no allocation column. The measured operation includes document construction, layout, font embedding, compression, and in-memory serialization. On `net10.0` an `OnePdfLayout` lane lays out the same report with OnePDF.Layout 1.29.0, registering the same Carlito faces per document. OnePDF.Layout tags its output by default, so that lane also builds a structure tree that the QuestPDF and MigraDoc lanes do not write. A `MiPdf` lane lays out the same report with miPDFlib 1.11.1's `LayoutDocument`: a level-1 heading paragraph, the narrative paragraphs and a header-plus-body table in Carlito loaded once per document; it writes an untagged PDF. On `net10.0` a `Meziantou` lane lays out the report with Meziantou.Framework.Pdf 1.0.27's `PdfFlowDocument` and the same Carlito faces. It tags its output by default, like OnePDF.Layout.
- `MiPdfLikeForLikeGenerationBenchmarks` (`net10.0`): OfficeIMO and miPDFlib 1.11.1 generate the same report with the same work. Both use A4 with 32 pt margins, Carlito Regular for body text and Carlito Bold for the heading and header row, columns weighted 2:2:1:1, an outline built from the headings, and kerning; OfficeIMO saves without its loss check and does not size columns from their content. Setup reopens both PDFs and requires every page title, narrative and table row. The libraries still differ in ways the settings cannot remove: OfficeIMO clips every table cell, colours text from the theme and applies the font's ligatures, while miPDFlib compresses content streams harder (close to zlib level 9 where OfficeIMO uses level 6) and embeds larger font subsets. It is not part of the published comparison; run it with `--filter "*MiPdfLikeForLike*"`.
- `PdfInvoiceGenerationBenchmarks`: OfficeIMO.Pdf, QuestPDF 2026.5.0, and iText directly compose the same two-page branded invoice from one prepared model, with the same logo, fonts, and visible content. Setup reopens every PDF and requires the page count, parties, seller VAT identifier, dates, every line description/quantity/unit price/VAT/net amount, intermediate totals, purchase order, payment data, note, terms, payable amount, and approval names before timing begins. On `net10.0` an `OnePdfLayout` lane composes the same invoice with OnePDF.Layout 1.29.0, which tags its output by default. This is a PDF composition-engine comparison; it deliberately does not use OfficeIMO's typed invoice renderer.
- `PdfTypedInvoiceWorkflowBenchmarks`: OfficeIMO alone captures the typed invoice, calculates and serializes its EN 16931 CII representation, renders the branded visible document, and embeds the exact electronic invoice bytes. Setup validates both visible content and the attachment. It is an absolute workflow-cost measurement, not a competitive ranking against general-purpose PDF libraries.
- `PdfHtmlBenchmarks`: OfficeIMO.Html.Pdf, PeachPDF, PdfPecker, iText pdfHTML, and Chromium through HtmlTinkerX parse and render the exact same HTML string. Every engine emits tagged PDF bytes and must preserve the exact page count, authored text and semantic-owner order before its measurements are accepted. The HTML admission contract below is stricter than the general numeric-cell comparison. The managed engines include HTML/CSS parsing, paged layout, and in-memory serialization. Chromium reuses one HtmlTinkerX-owned browser session per benchmark case; each measured operation still replaces and reparses the complete page before printing, so warmed browser throughput is not mislabeled as process startup. Chromium renders in its own process, so this suite records no allocation column. On `net10.0` a `Meziantou` lane prints the same document with Meziantou.Framework.WebPlatform.PdfRendering 1.0.27, a managed browser engine that writes a tagged PDF; scripts stay off.
- `PdfHtmlPayloadBenchmarks`: OfficeIMO.Html.Pdf, PeachPDF, and PdfPecker render exact 21 KiB plain-text, table-heavy, and multilingual HTML payloads as tagged PDFs. Every payload uses the same bundled Carlito regular and bold bytes as its primary CSS family in all three engines. Admission requires both faces to be embedded and used for every decoded text sample; the multilingual case additionally checks every measured Latin, Greek, and Cyrillic sample. It therefore runs portably without host-font dependencies or role mismatches. The quick runner uses BenchmarkDotNet's process-isolated `Dry` job for cold-start evidence; full runs measure warmed throughput. Cleanup reopens each result, checks page count, first/last content, the unique terminal marker, all multilingual samples and shared font usage, and reports HTML bytes, PDF bytes, pages, and extracted-text length. The engines do not do identical work beyond that contract: OfficeIMO also tags table row groups and `/Headers` associations for every data cell, and returns a conversion report with paint, clipping and font-coverage diagnostics on every run. PeachPDF and PdfPecker return no conversion report. On net10.0 OneRender (with OneRender.Pdf) renders the same payloads through `HtmlPdf.ToPdf` with the shared Carlito faces registered on a font provider created once per case; it passes the same admission. Meziantou.Framework.WebPlatform.PdfRendering takes the two Carlito faces through the document's font set and passes the same admission. PeachPDF (0.9.25 and 0.10.1) also fails `PdfHtmlBenchmarks` admission on the semantic-owner order check, so its timings in that lane are not like-for-like; its `PdfHtmlPayloadBenchmarks` lanes pass. OneRender is not in `PdfHtmlBenchmarks`: OneRender (checked again with 1.7.0) opens structure elements in paint order, so the report's `Figure` precedes its `H1` in the structure tree and fails the semantic-owner order check.
- `PdfFormatConversionBenchmarks` and `PdfExtendedFormatConversionBenchmarks`: all fourteen advertised OfficeIMO source routes parse deterministic source bytes and produce a PDF in one measured operation. DOCX, XLSX, PPTX, HTML, Markdown, RTF, AsciiDoc, LaTeX, MHTML, OneNote, ODT, ODS, ODP, and Visio outputs are reopened independently; every lane requires all four semantic fields for each of 120 records and reports source bytes, PDF bytes, pages, and extracted-text length. This is an OfficeIMO route-health benchmark, not a third-party comparison: adapters with materially different format contracts are not forced into artificial parity. The shared runner can execute this local health lane, but never writes it to the library-comparison evidence catalog, including when `all` or `-Publish` selects it.
- `PdfTableLayoutScalingBenchmarks`: OfficeIMO.Pdf composes a worksheet-shaped seven-column table with shrink-to-fit enabled at 5, 6, 30, and 120 data rows. Separate plain-cell and explicit-rich-font cases cover both the lightweight and repeated-probe sizing paths. Each measured operation includes document construction, layout, pagination, and serialization. Cleanup reopens the artifact and checks every row marker, so the suite exposes both the 5-to-6 boundary and sustained allocation growth without accepting missing middle rows.
- `PdfWordStructureScalingBenchmarks`: OfficeIMO.Word loads DOCX bytes and converts multi-level lists, multi-paragraph tables, nested tables, and a single cell containing 5, 6, 30, or 120 paragraphs. Each operation includes package loading, structural projection, PDF layout, pagination, and serialization. Cleanup reopens the artifact, checks every generated paragraph marker, and requires each list item to remain a distinct rendered marker line across three indentation levels.
- `PdfOfficeDocumentScalingBenchmarks`: OfficeIMO.Word and OfficeIMO.PowerPoint load DOCX and PPTX bytes and convert them to PDF at 25 and 50 pages or slides. Word pages carry a header and footer, mixed run formatting, an eight-row table, numbered and bulleted lists, and periodic images and charts; slides carry text boxes, shapes, an image, and alternating charts and tables. The larger input is exactly twice the smaller one, so a time or allocation ratio well above two points at work that grows faster than the document. Cleanup reopens each PDF and requires at least the requested page count and every page or slide marker; it does not reject extra pages.
- `PdfStructuredFormatScalingBenchmarks`: OfficeIMO.Markdown, OfficeIMO.Excel, OfficeIMO.Word, and OfficeIMO.Html parse deterministic structured inputs containing headings, lists, worksheet-style tables, and nested-table content at 5, 6, 30, and 120 records, then render them to PDF. Each format is a separate logical benchmark group because its source uses native format structures; ranks compare record-count scaling only within that format and are not cross-format rankings. Each operation includes source parsing, document projection, PDF layout, pagination, and serialization. Cleanup reopens every PDF and validates all four semantic fields for every generated record so scaling evidence cannot pass after silently dropping content.
- `PdfReadBenchmarks`: OfficeIMO.Pdf, PdfPig, and iText open identical bytes, enumerate every page, and extract the complete text payload. The corpus is repeated for OfficeIMO-, QuestPDF 2026.5.0-, PeachPDF-, MigraDoc-, and iText-produced PDFs to avoid a single-producer result. On `net10.0` OnePDF 1.29.0 adds two lanes: `OnePdf` extracts every page in reading order on one thread, like the other readers, and `OnePdfParallel` uses OnePDF's default whole-document extraction, which reads up to four pages at once. Both build words, lines and blocks and detect repeated headers and footers, which the other readers do not. A `MiPdf` lane opens the bytes with miPDFlib 1.11.1 and calls `PdfDocument.ExtractText()` with its defaults (position-sorted reading order with column detection, pages joined by form feeds); it passes the same validation. On `net10.0` a `Meziantou` lane reads each page's text with Meziantou.Framework.Pdf 1.0.27, which returns it in content order instead of rebuilding a reading order. Every library except iText opens the byte array itself; iText is handed the same bytes as a stream. Before December 2026 the OfficeIMO read, merge, split and page-selection lanes also loaded a stream, which copies the input, so their older allocation figures include that copy.
- `PdfStructuredReadFastBenchmarks` and `PdfStructuredReadCompleteBenchmarks`: separate OfficeIMO-only route-health suites for the one canonical `PdfDocument.Load(...).Read(...)` contract. Both routes include source snapshotting, parsing, glyph recovery, word/line grouping, recursive XY-cut reading order, semantic classification, logical projection, and table extraction; `Structured` additionally applies document-wide evidence. Keeping the profiles in separate BenchmarkDotNet classes prevents shared ranks or baselines between unequal work. The runner excludes both suites from comparison publication, both gate their page/table invariants, and `Structured` additionally gates the labelled document-wide semantic contract it promises. Its labelled Easy fixture uses two pages, rather than the general one-page Easy scenario, because running-header/footer recovery requires repeated document evidence. The deterministic benchmark and scorecard raise only their document-wide work ceiling as a function of fixture page count so the 100-page case measures the complete route; production read defaults remain unchanged.
- `PdfSplitBenchmarks`: OfficeIMO, iText, and PDFsharp split the same OfficeIMO- and iText-produced documents into single pages and fixed-size bundles and serialize every part to bytes. On `net10.0` an `OnePdf` lane splits with OnePDF 1.29.0's `PdfDocument.Split`, and a `MiPdf` lane with miPDFlib 1.11.1's `PdfDocument.Split`. A `Meziantou` lane copies the pages into new Meziantou.Framework.Pdf 1.0.27 documents.
- `PdfMergeBenchmarks`: all three engines merge the same ordered source set into serialized bytes that preserve the exact page-marker sequence. On `net10.0` an `OnePdf` lane merges with OnePDF 1.29.0's `PdfDocument.Merge`, and a `MiPdf` lane with miPDFlib 1.11.1's `PdfDocument.Merge`. A `Meziantou` lane appends every page to one Meziantou.Framework.Pdf 1.0.27 document.
- `PdfPageSelectionBenchmarks`: all three engines extract the same reversed, non-contiguous page selection into serialized bytes that preserve that order. On `net10.0` an `OnePdf` lane imports the selection into an empty document with one OnePDF 1.29.0 `ImportPages` call, and a `MiPdf` lane copies it with miPDFlib 1.11.1's `PdfDocument.ExtractPages`; a `Meziantou` lane adds the selected pages to an empty Meziantou.Framework.Pdf 1.0.27 document. OnePDF's page import carries bookmarks, form fields and the tagged structure of the imported pages by default (`PdfImportOptions`), and the three OnePDF page-operation lanes keep those defaults.

- `PdfReverseConversionBenchmarks`: five isolated PDF producers feed the same DOCX, HTML, XLSX-table, editable-PPTX, ODT, ODS, editable-ODP, and PNG reconstruction routes. Each case validates the complete generated source and checks its target before timing. Target checks cover page scope, editable structures, narrative or table-row retention, and raster output as applicable. The timed methods include PDF parsing, projection, and target serialization. Run this lane through `Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfreverse`.
- `page-render` (`dotnet run -c Release -f net10.0 -- page-render [--pages 4] [--samples 5] [--input file.pdf] [--output report.md]`): OfficeIMO and PDFium (Docnet.Core 2.6.0) render the first pages of every producer's Medium report, plus any `--input` files, to PNG at 1x and 2x. The report has one row per engine. PDFium pixels are composited on white and encoded with the same OfficeIMO PNG encoder, so every engine produces complete PNG bytes; PDFium's render-only time is listed beside it. Every page must have matching dimensions (within the one-pixel rounding difference) and visible ink in both engines. The two renderers antialias text differently, so the report gives the mean luma difference and the share of pixels within 32 luma levels as similarity, not as a pass/fail equality check. Docnet fits a page with a fractional size into whole pixels, which shifts PDFium's content by up to a pixel and lowers the similarity of such pages without an OfficeIMO difference. miPDFlib 1.11.1 renders the same pages with `PdfRenderer.RenderToPng` at 72 DPI times the scale (its default white background, its own PNG encoder). Its pages must have OfficeIMO's dimensions within one pixel and visible ink, and its similarity to PDFium is reported beside OfficeIMO's. OneImage.Pdf 1.13.0, which draws OnePDF's pages with OneImage, and Meziantou.Framework.Pdf 1.0.27 render the pages at the same resolution under the same checks, each with its own default PNG encoder. The KiB/page column is managed allocation on every thread for the whole operation, opening the document included; earlier reports counted the calling thread only.
- `PdfTableExtractionBenchmarks` (`net10.0`): OfficeIMO's structured read and Tabula 1.0.1's lattice (ruling-line) extractor return the tables of every page from the Easy and Medium reports. Inputs come from PeachPDF, MigraDoc and iText, whose tables carry a complete drawn grid; QuestPDF's scenario draws row rules only and OfficeIMO's own output is excluded, so every lane does the same validated work. Setup requires every source table row, header included, with its exact cells from both libraries.
- `KillerPdfReadBenchmarks`, `KillerPdfMergeBenchmarks`, `KillerPdfSplitBenchmarks`, `KillerPdfPageSelectionBenchmarks` and `KillerPdfRenderBenchmarks` (`net10.0` only, because KillerPdf.Engine 2.0.0 ships only `net10.0` assets): OfficeIMO and KillerPDF read every page's text from the Easy, Medium and High reports; merge 10 or 25 four-page documents (KillerPDF imports the pages into the first document as one incremental revision, its documented merge route); split into single pages or bundles; extract the reversed, non-contiguous page selection; and render the first four Medium pages to PNG at 1x and 2x. Inputs come from OfficeIMO and MigraDoc. KillerPDF's BGRA pixels are composited on white and encoded with the same OfficeIMO PNG encoder at the pixel size OfficeIMO chose. Setup validates every output before timing with PdfPig and the shared page-operation checks, and the render lanes must match pixel sizes and show ink on every page.
- `PdfCorpusReadBenchmarks`: OfficeIMO, PdfPig, and iText extract four prepared large documents: a 500-page OfficeIMO PDF, the 492-page NIST SP 800-53 Rev. 5, an 85-page Type3-font fixture, and a 258-page 12.9 MB PDF/A fixture. On `net10.0` OnePDF 1.29.0 adds `OnePdf` (one thread) and `OnePdfParallel` (its default page parallelism) lanes, held to the same page count and token-recall threshold, and Meziantou.Framework.Pdf 1.0.27 adds a `Meziantou` lane under the same checks.
- `PdfMarkdownExtractionBenchmarks` (`net10.0`): OfficeIMO's `ExtractMarkdown` and miPDFlib 1.11.1's `PdfLayoutExport.ToMarkdown`, both with default options, open the same bytes and export the whole document as Markdown. Setup requires every page title as an ATX heading, every narrative in paragraph text and every table row, header included, as a pipe-table row with exactly the source cells. Whether a narrative stands as its own paragraph and whether the header row is the pipe table's header line are scored but not required. Only the Easy reports of QuestPDF, PeachPDF, MigraDoc and iText pass for both engines, so only those are timed. On OfficeIMO-produced reports miPDFlib joins the Amount and Status columns, and from the Medium scale up its default export leaves out the page titles of the other producers' reports (and the first narrative on MigraDoc's pages). OfficeIMO passes every producer and scale; on QuestPDF, MigraDoc and iText reports it writes an empty header line and keeps the column titles as the first body row. Run `markdown-structure` (below) for the full score table. The two exports also differ beyond this contract: OfficeIMO also writes page separators, numeric column alignment and images, which the check ignores.

The split, merge, and page-selection suites use 5-, 20-, 100-, and 500-page source scales. Each scale runs both a standard page (one narrative paragraph and four table rows) and a dense page (three paragraphs and twelve rows). At 500 pages, selection extracts 125 pages in reverse order, merge combines 50 ten-page documents, and split emits either 500 single-page files or 25-page bundles. Every scale and density keeps the same source and output validation for each engine.

Every timed producer/read combination must first pass page-count and complete deterministic-content validation. Split, merge, and selection time the operation through serialized output bytes; their setup opens every engine's outputs with PdfPig and checks output count, page count, order, and every required narrative and table row. Earlier runs also reopened each output with the producing engine inside the timed operation. Those readers do different amounts of work (PDFsharp's import mode parses every object, others resolve only the page tree), so the reopen was removed and the comparisons were renamed `pdf-split-to-bytes`, `pdf-merge-to-bytes` and `pdf-page-selection-to-bytes`. A failed or mutation-blocked workflow is reported as compatibility evidence and is not published as a performance result.

## Interoperability corpus

`Corpus/pdf-corpus.json` combines repository fixtures, generated documents, and pinned public files. Downloaded files are opt-in, written under an ignored output directory, and accepted only when their SHA-256 matches the manifest. The corpus currently covers:

- native Microsoft Word, Excel, and PowerPoint exports, with an opt-in Windows COM lane that regenerates all three producers;
- a 25-page OfficeIMO.Word source with tables, chart, SmartArt, image, links, lists, headers, and footers, plus its OfficeIMO PDF and structured conversion diagnostics;
- a 500-page OfficeIMO.Pdf document;
- NIST SP 800-53 Rev. 5 and IRS Form W-9;
- a W3C standards document;
- CC0 veraPDF Type0/ToUnicode, Type3-font, and large PDF/A fixtures;
- a two-column ACL paper with Chinese examples, a tagged PDF Association invoice, and CC0 filled-form and image-only scan fixtures.

`Corpus/pdf-corpus-extended.json` adds 64 independently produced files: qpdf, veraPDF, PDF 2.0 and PDF/UA reference fixtures, multilingual ACL papers, Japanese and United States government documents, LibreOffice, Word, InDesign, Ghostscript, cairo and scanner output. It covers xref and object streams, linearized, incremental, encrypted, damaged, tagged and PDF 2.0 files, CID and Type3 fonts, and JBIG2, JPX and CCITT images. Pass it with `--additional-manifest`. Entries with a `sourcePath` are committed under `Sources/OfficeIMO.TestAssets/Pdf/IndependentCorpus` and are read from there; the URL and SHA-256 stay authoritative, and files above 2 MB are still downloaded. The 2026-11-10 run records the observed failures by root cause.

The read oracle is PdfPig, with iText fallback when PdfPig cannot read a file. OfficeIMO's canonical structured read is compared by duplicate-aware, per-page token recall. Labelled `expectedText` values independently gate OfficeIMO text instead of inheriting an oracle defect. A `pageExpectations` entry can require exact table, image, image-region, and figure counts plus a minimum vector-primitive count. Each declared table has its own exact row and column shape and exact required cells, so text from unrelated tables cannot satisfy the contract and extra false-positive tables fail validation. Feature labels remain reporting dimensions rather than implicit correctness claims. Corpus reading opts into `PdfLoadOptions.IncludeArtifactText` so headers, footers, and chart decorations are included in the same visual-text contract as the comparison readers. The schema-3 corpus report records the observed semantic counts and also aggregates read failures, elapsed time, and managed allocations by tier and feature. These single-pass corpus observations diagnose document classes; BenchmarkDotNet remains the statistical performance source.

The OfficeIMO.Word source contains a SmartArt process diagram. The OfficeIMO PDF must retain all three node labels on page two. Its conversion report records the approximate geometry as `native-smart-art-layout-approximated`. The Windows Office COM lane opens the same DOCX, adds a Word-native SmartArt object through `Shapes.AddSmartArt`, and exports it through Microsoft Word. It also creates an Excel workbook with a table, chart, tightly positioned identifiers, and multilingual cells, plus a PowerPoint deck with a table, multilingual text, and a process diagram. Word, Excel, and PowerPoint export their own PDFs. Validation checks producer-specific page counts, independently labelled multilingual text, and semantic structures before comparing duplicate-aware token recall with the independent oracle. New, unrecognized Word conversion-loss diagnostics fail corpus preparation.

After a read pass, the corpus selects the last, middle, and first pages, splits that result into single-page documents, merges them again, and independently verifies order and token retention. OfficeIMO intentionally blocks unsafe full rewrites of documents whose forms, signatures, tagged content, active content, outlines, xref streams, or object streams cannot yet be preserved. The JSON report records these as `Blocked` with machine-readable mutation blocker codes, separately from failed output validation. Those blockers identify manipulation work to implement; the runner does not bypass them.

## Measurements

BenchmarkDotNet reports mean/median timing, statistical error, rank, GC collections, and managed allocated bytes per operation. `Allocated` is managed allocation volume, not peak memory or total resident memory. This distinction matters for QuestPDF because its Skia work uses native memory and for Chromium because the browser process is outside the benchmark host's managed heap.

The artifact evidence runner complements BenchmarkDotNet with a fresh worker process per engine and iteration. It samples the complete worker process tree, including Chromium and its descendants, from process start through renderer shutdown. Complete, admitted runs with valid samples have a comparable process boundary; sampled peak working set remains a resident-memory observation rather than exact allocation accounting. The existing `OfficeIMO.Pdf.Benchmarks` budget runner remains the OfficeIMO-only source for sampled peak managed heap and retained writer-buffer evidence.

Deep deterministic-content validation remains outside measured operations. The manipulation benchmarks deliberately include the equivalent producer-native post-save reopen described above. Output byte length is observed but is not treated as a correctness substitute: compression and font subsetting legitimately produce different file sizes.

## Run

Generate the reviewable direct-PDF invoice bundle before interpreting invoice benchmark timings. This route renders the same prepared two-page invoice through OfficeIMO.Pdf, QuestPDF 2026.5.0, and iText, validates the complete text and numeric contract, and writes three PDFs plus two PNG page previews per engine. `invoice-evidence.json` hashes every artifact and records the exact OfficeIMO commit/tree, source cleanliness, target framework, runtime, operating system, process architecture, and QuestPDF package and assembly versions.

```powershell
$output = Join-Path 'Ignore/Benchmarks/PdfInvoiceEvidence' (Get-Date -Format 'yyyyMMdd-HHmmss')
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj `
    -c Release `
    -f net10.0 `
    -- invoice-evidence `
    --output $output `
    --require-clean-source
```

The comparison dependencies remain local benchmark tools. Review their current license terms before publishing the PDFs, previews, source adaptations, or benchmark claims outside this repository.

Generate a reviewable HTML-to-PDF evidence bundle before interpreting benchmark timings. This command requests two or more renders of the same deterministic HTML from OfficeIMO, PeachPDF, PdfPecker, iText pdfHTML, and Chromium through HtmlTinkerX. It writes the source HTML, produced PDFs, first-page PNG previews, and schema-4 `html-pdf-evidence.json`. The report records artifact admission, cancellation, timing and memory comparability, and exact-byte, semantic and visual repeatability separately. The PdfPecker entry records the restored package version, source commit, package SHA-512, and SHA-256 hashes of its own license and bundled-component notices. A rejected engine remains visible with its PDF and failure details; it cannot enter a published speed comparison. No workload changes its input to work around a particular engine.

For this horizontal, single-column report, admission follows mixed content/child `/K` order and binds page-scoped marked content to the authored heading, paragraph and table-cell owners. Non-whitespace text, case, punctuation, occurrence counts and page ownership must match. A separate spatial check verifies visible source order. Unique page-bound table or row marked-content references may contain decorative paint only; decoded non-whitespace text there is rejected. Form XObject and explicit `/Stm` marked-content scopes are outside this fixture gate.

A rejected attempt retains the available PDF, worker metadata, logs, observations and previews with hashes. The runner stops further iterations for that engine and continues the other engines. Per-engine status, requested iterations, skipped iterations and failures remain in the report; any incomplete or rejected engine prevents aggregate comparability. Repeatability is reported independently and does not turn a rejected attempt into a timing result.

Every conversion iteration runs in a fresh worker. The coordinator validates and renders previews only after the worker exits, so its own PDF inspection and rasterization memory is excluded. The report records the sampler identity, sample count, observed process-count range, and peak working set for each worker tree. When Poppler's `pdftoppm` is on `PATH`, the runner also creates independent external previews. Use `--require-external-rasterizer` for a visual gate that must fail when Poppler is unavailable.

```powershell
$repoRoot = if ($env:EVOTEC_GITHUB_ROOT) { $env:EVOTEC_GITHUB_ROOT } else { 'C:\Support\GitHub' }
$env:HTMLTINKERX_PROJECT_PATH = Join-Path $repoRoot 'HtmlTinkerX/Sources/HtmlTinkerX/HtmlTinkerX.csproj'
$output = Join-Path 'Ignore/Benchmarks/HtmlPdfEvidence' (Get-Date -Format 'yyyyMMdd-HHmmss')
try {
    dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj `
        -c Release `
        -f net10.0 `
        -- html-evidence `
        --output $output `
        --scale Easy `
        --iterations 3 `
        --require-external-rasterizer `
        --require-clean-source
} finally {
    Remove-Item Env:HTMLTINKERX_PROJECT_PATH -ErrorAction SilentlyContinue
}
```

The evidence runner validates artifacts but is not a statistical performance runner. Continue to use BenchmarkDotNet through the shared script for performance results.

After a reviewed Windows or Linux High-scale run, validate every referenced PDF and preview against the report and write the compact committed summary. Export requires a complete schema-4 run with all five engines admitted, valid memory samples, semantic and visual repeatability, and exact OfficeIMO byte repeatability. A retained rejection is useful compatibility evidence but cannot pass this publication gate. Raw PDFs and PNGs remain temporary; the summary retains their paths, sizes, SHA-256 hashes, aggregate manifest hash, exact source commits, contracts, and measurements:

```powershell
pwsh Build/Export-HtmlPdfArtifactEvidence.ps1 `
    -EvidencePath $output `
    -Platform windows `
    -OutputPath Build/HtmlPdfArtifactEvidence/html-pdf-artifact-evidence-net10.0-windows-high.json

pwsh Build/Test-HtmlPdfArtifactEvidence.ps1
```

The release gate requires matching Windows and Linux summaries from the same clean OfficeIMO and HtmlTinkerX source commits. Only the exact unchanged committed schema-2 archives remain accepted as historical payloads; they retain the same source-freshness checks. Any production renderer or evidence-runner change makes the summaries stale. A package-pin-only HtmlTinkerX change is instead proven by the packed browser consumer gate because these runs compile the recorded HtmlTinkerX source checkout directly.

Run one quick correctness/performance smoke through the shared PowerForge evidence path:

```powershell
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfgenerate -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfinvoice -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfinvoiceworkflow -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfhtml -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfhtmlpayload -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfformats -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfread -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfstructuredread -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfnative -Profile full -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfsplit -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfmerge -Profile diagnostic -Framework net10.0
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfselect -Profile diagnostic -Framework net10.0
```

For a reader run whose generated PDFs must have the same byte hashes in every
worker, prepare the fifteen producer/scale inputs once, then admit the manifest
explicitly. Preparation uses the existing generators and validates every input;
each benchmark worker checks the selected bytes and prints their SHA-256 before
timing. The three readers share those bytes. This optional input mode leaves
normal generation in `GlobalSetup` available when the variables are unset.

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- prepare-read-inputs --output Ignore/Benchmarks/PdfComparisons/read-inputs
$env:OFFICEIMO_PDF_READ_INPUT_ROOT = (Resolve-Path Ignore/Benchmarks/PdfComparisons/read-inputs).Path
$env:OFFICEIMO_PDF_READ_INPUT_MANIFEST_SHA256 = (Get-FileHash "$env:OFFICEIMO_PDF_READ_INPUT_ROOT/pdf-read-inputs.json" -Algorithm SHA256).Hash
try {
    pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfread -Profile full -Framework net10.0
} finally {
    Remove-Item Env:OFFICEIMO_PDF_READ_INPUT_ROOT
    Remove-Item Env:OFFICEIMO_PDF_READ_INPUT_MANIFEST_SHA256
}
```

The manifest lists every producer and scale exactly once. A missing manifest,
changed manifest or PDF hash, invalid input identity, or failed content validation
rejects the run. Preserve the manifest and the worker markers with its raw
BenchmarkDotNet output. Compare this explicit prepared-input cohort separately
from historical runs that generated PDFs independently in each worker and did
not retain their byte hashes.

A paired Windows reader record compared reader sources `7a6e8831` and `e835d297`
across 19 inputs and 57 engine cases with BenchmarkDotNet's raw measurements from both
runs. It belonged to the earlier benchmark catalog, which was retired without importing
its results; the record stays in Git history at
`5e5a2dda74:Website/static/data/benchmarks/library-comparisons/support/reader-pair-7a-e835.json`.
Current reader results come only from fresh runs recorded in the
[benchmark evidence catalog](https://officeimo.com/data/benchmarks/evidence/index.json).

Pass `-KeepBenchmarkFiles` when worker binaries and child build binlogs are
needed for identity verification and diagnostics. It forwards BenchmarkDotNet's
`--keepFiles` and `--generateBinLog` options and records both in provenance.
For example, keep build and result files in owned paths:

```powershell
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfread -Profile full -Framework net10.0 -BuildArtifactsPath Ignore/Benchmarks/PdfComparisons/retained-build -OutputRoot Ignore/Benchmarks/PdfComparisons/retained-run -KeepBenchmarkFiles
```

Capture the generated worker, dependency/runtime configuration, product binaries,
copied fixtures and build binlogs immediately after each lane, before another run
can reuse the worker directory. Retention is off by default. Remove the retained files from
your task-owned build/output paths after verification; this option does not
change timed methods, warmups or iteration policy.

To validate a specific HtmlTinkerX source checkout, pass either its repository root or project path. The runner records the exact clean HtmlTinkerX commit and carries the project reference into BenchmarkDotNet child builds. Without this option, the benchmark uses the pinned package version:

```powershell
$repoRoot = if ($env:EVOTEC_GITHUB_ROOT) { $env:EVOTEC_GITHUB_ROOT } else { 'C:\Support\GitHub' }
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 `
    -Workload pdfhtml `
    -Profile diagnostic `
    -Framework net10.0 `
    -HtmlTinkerXRoot (Join-Path $repoRoot 'HtmlTinkerX')
```

Use `-Profile standard` or `-Profile full` for results that can be published. `-Publish` is rejected for a diagnostic run and updates the shared benchmark evidence catalog. Raw BenchmarkDotNet artifacts stay under the ignored output root.

The real-world invoice lane is deliberately local-only and is not written to the
shared evidence catalog. Its normal build uses QuestPDF 2026.5.0 under that release's
Community MIT License. QuestPDF 2026.6.0 and later use different terms that restrict
use by competing PDF products; the pinned public evidence therefore must not be
described as a current-version QuestPDF result. iText remains AGPL/commercial. Review
the controlling license before publishing comparative artifacts or distributing
benchmark binaries. These restrictions do not apply to the OfficeIMO-only showcase.

A different QuestPDF release is the `questpdf-latest` library in
[`Build/Benchmarks/Libraries`](../../Build/Benchmarks/Libraries). It runs only
after you review its licence, accept it with `-AcceptLibraryLicense questpdf-latest`,
and set your own licence type in `OFFICEIMO_QUESTPDF_LICENSE_TYPE`. Acceptance is a
record of your decision, not a licence grant. These runs reject website
publication, never update the shared catalog, and delete their temporary artifacts
unless `-KeepArtifacts` is supplied:

```powershell
$env:OFFICEIMO_QUESTPDF_LICENSE_TYPE = '<your licence type>'
pwsh Build/Run-InternalQuestPdfBenchmarks.ps1 `
    -QuestPdfPackageVersion 2026.9.0 `
    -Workload pdfgenerate `
    -Profile diagnostic `
    -AcceptLibraryLicense questpdf-latest
```

Validate the nine exact 21 KiB payload cases without measuring speed:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- html-payload-evidence --output Ignore/Benchmarks/HtmlPayloadEvidence
```

The command uses the benchmark's own rendering and artifact checks, saves each input and PDF, and records any rejection in `html-payload-evidence.json`.

For a longer warmup and calibration of the same nine cases, run `pwsh Build/Run-LibraryComparisonBenchmarks.ps1 -Workload pdfhtmlpayload -Profile full -Framework net10.0 -MeasurementProfile WarmedV1`. This opt-in profile uses a one-second pilot target, 64–128 warmup iterations and 30–60 measured iterations, retains outliers, and records its exact job arguments under a separate comparison identity. Inspect the chronological raw measurements for continuing drift before describing the results as stable warm throughput.

### HTML head-to-head corpus

`html-head-to-head` compares OfficeIMO.Html, PeachPDF and PdfPecker with Chromium as the reference across a whole document corpus: an invoice, a five-page tour, a 30-page table report, sixteen focused feature pages, OfficeIMO qualification fixtures and, when a local clone is supplied, samples from the peer repositories. Authored pages live in `Corpus/HeadToHead`. Peer samples are read from the clone and are not committed. Results are grouped by provenance, so a fixture from one engine's own test suite cannot stand for the whole corpus.

Every engine runs with its default fonts and options, A4 and tagged output, in its own worker process. A timed first document includes browser start-up where there is one; cold runs report that first document and its peak RSS. Warm and parallel runs first warm up for 30 documents or 20 seconds, whichever comes first, so the just-in-time compiler has optimised a slow engine as fully as a fast one (`--warmup` and `--warmup-seconds` change this). Every timed render must return a complete PDF. The worker records wall and CPU time, allocation, peak RSS and parallel throughput. `html-head-to-head-stages` splits OfficeIMO's warm cost into parsing, layout alone and the full conversion; `ToPdf` writes the PDF while converting, so writing is part of that last stage. Fidelity is judged afterwards by one independent rasteriser: `pdftoppm` at 96 DPI against the Chromium page. The ink score is the mismatch on lightly blurred pages divided by the ink present on either page, so antialiasing does not dominate and blank margins do not flatter a result. Read the scores with the contact sheet: Chromium does not implement every CSS feature in the corpus, and a score only measures distance from Chromium.

Requires Pillow plus `pdftoppm`, `pdftotext`, `pdfinfo`, `pdffonts` and `qpdf` on `PATH`. When Chromium is selected, HtmlTinkerX installs the matching revision before timing starts.

```sh
python3 Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/HeadToHead/h2h.py corpus --out "$OUT/corpus" --peers "$PEER_CLONES"
dotnet build Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0
dotnet Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/bin/Release/net10.0/OfficeIMO.Pdf.Benchmarks.Comparisons.dll html-head-to-head --corpus "$OUT/corpus" --output "$OUT/run" --cold 3 --warm 15 --warm-seconds 10 --parallel 4 --timeout 400
dotnet Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/bin/Release/net10.0/OfficeIMO.Pdf.Benchmarks.Comparisons.dll html-head-to-head-diagnostics --corpus "$OUT/corpus" --output "$OUT/run/officeimo-diagnostics.json"
python3 Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/HeadToHead/h2h.py deploy --out "$OUT/deploy"
python3 Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/HeadToHead/h2h.py analyze --run "$OUT/run" --corpus "$OUT/corpus"
python3 Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/HeadToHead/h2h.py sheet --run "$OUT/run"
```

`results.md` holds the per-document table and `contact/index.html` shows the pages side by side. Timing is host-dependent; repeat the run and compare medians. Appending a second run to the same output directory adds to those medians.

For isolated build output, pass `-BuildArtifactsPath` to the comparison wrapper. The artifact exporter accepts `-InspectionAssemblyDirectory` when the matching Release PDF and Core assemblies live outside their usual project folders. Load the `net10.0` inspection assemblies from PowerShell 7.6 or later.

For a local short engineering run without catalog updates:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfGenerationBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfInvoiceGenerationBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfTypedInvoiceWorkflowBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfHtmlBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfHtmlPayloadBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*Pdf*FormatConversionBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfTableLayoutScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfWordStructureScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfStructuredFormatScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfOfficeDocumentScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfReadBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfStructuredRead*Benchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfAnalysisScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfCatalogPageOperationScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfMergeApiScalingBenchmarks*" --job Short
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- --filter "*PdfPageImport*ScalingBenchmarks*" --job Short
```

Score page text from every reader against the exact logical text of the generated report (title, narrative, then table rows in column order). Every producer writes the same model, so the truth needs no labelling. Content error counts missing and extra words regardless of order; order error is the word edit distance against the logical sequence:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- text-quality --output Ignore/Benchmarks/PdfComparisons/text-quality.md
```

Score both Markdown exports against the same reports at every scale and producer (headings, narratives, own paragraphs, table rows, header lines):

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- markdown-structure --output Ignore/Benchmarks/PdfComparisons/markdown-structure.md
```

These single-column generated pages measure word recovery and table-row order. For multi-column and real-world pages, score OfficeIMO, OnePDF and PdfPig against a directory of PDFs with reference text (`pdf/<name>.pdf` and `truth/<name>.json`). OnePDF publishes two such sets, `testdata/realworld` and `testdata/generated`, in [its repository](https://github.com/recursive-ai-oss/onepdf-csharp). Keep the files outside this checkout:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- text-quality --reference <directory> --output Ignore/Benchmarks/PdfComparisons/text-reference.md
```

One file of the published set restricts extraction. `Read()` respects that, so `OfficeIMO reading order` scores it as empty; OnePDF and PdfPig do not check it. Add `--ignore-permissions` to read such files too, when you are allowed to. The report then says so.

Add `--file <part of a name>` to score single files and `--dump <directory>` to keep the text each library returned. Content error is the character edit distance between the sorted words, and order error the edit distance between the word sequences. `OfficeIMO text` is `ExtractText()`, which keeps the rows of the page by contract, so columns count as order errors there. `OfficeIMO reading order` is `Read().Text`.

On Windows the project also builds for `net472`, the runtime of Windows PowerShell 5.1. That build contains the generation and read comparisons only; PeachPDF needs .NET 8, so the read lane there covers the OfficeIMO, QuestPDF, MigraDoc and iText producers and always generates its inputs in process:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net472 -- --filter "*PdfGenerationBenchmarks*" "*PdfReadBenchmarks*" --job Short
```

Generate the deterministic semantic accuracy report separately from timings:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- semantic-evidence --scale Medium --output Ignore/Benchmarks/PdfComparisons/semantic-accuracy.json
```

The report records labelled-region character error rate, pairwise reading-order accuracy, Kendall tau, per-kind precision/recall/F1, heading detection and exact-level F1, logical-table detection F1, cell-adjacency structure F1, and cross-page continuation-pair F1. Its generated corpus is a regression gate, not an independent estimate of real-world accuracy. Cell adjacency is a labelled structure score, not a claim of full TEDS equivalence. Whole-document CER, full tree-edit-distance TEDS, and independent-producer generalization remain explicitly unmeasured until suitable corpus annotations exist.

### External structured-parser validation

Use the structured suites only for parsers that perform the same semantic work.
The raw `PdfReadBenchmarks` and a save/rewrite benchmark are not comparable to
layout reconstruction. A useful external result should record the exact source
commit, runtime, machine, corpus hash, selected profile, failures, elapsed time,
and managed allocations. Run the statistical suite and semantic scorecard
separately:

```powershell
pwsh Build/Run-LibraryComparisonBenchmarks.ps1 `
    -Workload pdfstructuredread `
    -Profile full `
    -Framework net10.0

dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj `
    -c Release `
    -f net10.0 `
    -- semantic-evidence `
    --scale High `
    --output Ignore/Benchmarks/PdfComparisons/semantic-accuracy-high.json
```

The generated fixture is suitable for repeatability and regression checks, but
not for a general competitive accuracy claim. For that, run every parser on the
same independently labelled, redistributable documents and require the same
output contract: characters, pairwise reading order, heading kind and level,
header/footer classification, table detection and cell adjacency or TEDS,
cross-page continuation pairs, elapsed time, allocations, and failure rate by
document class. Publish the annotation schema and corpus hashes with the result.

Prepare and validate the real-document corpus before running its BenchmarkDotNet lane:

```powershell
dotnet run --project Sources/OfficeIMO.Pdf.Benchmarks.Comparisons/OfficeIMO.Pdf.Benchmarks.Comparisons.csproj -c Release -f net10.0 -- corpus --download --output Ignore/Benchmarks/PdfComparisons/corpus

pwsh Build/Run-LibraryComparisonBenchmarks.ps1 `
    -Workload pdfcorpusread `
    -Profile diagnostic `
    -Framework net10.0 `
    -PdfCorpusRoot Ignore/Benchmarks/PdfComparisons/corpus/files
```

The corpus workload is excluded from `-Workload all` because it requires opt-in downloads. Use `--only id-1,id-2` with the corpus command to rerun selected entries. `--additional-manifest path.json` appends one schema-1 manifest of generated or machine-local entries. An entry may set `password` for an encrypted source; such entries are read and compared but skip the manipulation step. The header may follow leading bytes, as ISO 32000 allows. Both the base and additional manifests are strict: unknown fields, invalid source combinations, missing local or downloaded SHA-256 hashes, out-of-range recall thresholds, and malformed semantic expectations fail before any document is read.

On Windows with Microsoft Word, Excel, and PowerPoint installed, this command regenerates all three Office-produced PDFs and validates OfficeIMO readback. COM remains an opt-in fixture producer and is not an OfficeIMO runtime dependency:

```powershell
pwsh Build/Run-PdfOfficeComCorpus.ps1 -Framework net10.0
```

## Benchmark-only libraries

Versions are pinned in the benchmark project so evidence is reproducible. Public QuestPDF measurements use QuestPDF 2026.5.0 under its embedded Community MIT License and display that version in the evidence. Newer QuestPDF versions are not silently substituted. PDFsharp/MigraDoc and HtmlTinkerX are MIT, PeachPDF is BSD-3-Clause, PdfPecker is MIT with the bundled-component notices from its exact package, PdfPig and miPDFlib are Apache-2.0, and OnePDF and OnePDF.Layout are `MIT OR Apache-2.0`, and the Meziantou.Framework packages are MIT. iText Core and pdfHTML are AGPL/commercial and KillerPdf.Engine is MPL-2.0; they remain isolated here for benchmark use; none of these libraries is linked by or distributed with an OfficeIMO runtime package.

The benchmark uses the maintained cross-platform PDFsharp 6.x package. PdfSharpCore 1.3.67 is not included: restoring it currently reports NuGet vulnerability advisories through its ImageSharp 1.0.4 dependency, while PDFsharp 6.x already covers the equivalent cross-platform split, merge, selection, and MigraDoc generation workflows.

## FreePDF runner

FreePDF (`io7.FreePDF` and `io7.FreePDF.Layout` 7.23.0, MIT) keeps the `PdfSharp` and `MigraDoc` assembly names, so it conflicts with PDFsharp-MigraDoc in this project and has its own opt-in runner, `OfficeIMO.Pdf.Benchmarks.FreePdf`, outside the solution. It compiles this project's scenario, generator and validation sources unchanged, including `MigraDocPdfGenerator.cs` and `PdfManipulationEngines.PdfSharp.cs`, so its report generation, merge, split and page-selection lanes do the same validated work as the lanes above, on `net10.0` and on `net472` (x64). Building with `-p:PdfSharpEngine=PDFsharp` compiles the same lanes against PDFsharp-MigraDoc 6.2.4 into `bin/pdfsharp`, so both engines can be compared on the same runtime. FreePDF has no text extraction, so it has no read lane.

```powershell
dotnet build OfficeIMO.Pdf.Benchmarks.FreePdf -c Release
dotnet build OfficeIMO.Pdf.Benchmarks.FreePdf -c Release -p:PdfSharpEngine=PDFsharp
dotnet Sources/OfficeIMO.Pdf.Benchmarks.FreePdf/bin/Release/net10.0/OfficeIMO.Pdf.Benchmarks.FreePdf.dll --filter "*" --inProcess
Sources/OfficeIMO.Pdf.Benchmarks.FreePdf/bin/Release/net472/OfficeIMO.Pdf.Benchmarks.FreePdf.exe --filter "*" --inProcess
```
