# Comparison scoreboard

This page compares OfficeIMO 4.0 (no Open XML SDK) with other .NET document
libraries in the repository's opt-in comparison benchmarks. For each lane it
gives OfficeIMO's figure next to the fastest and the least-allocating other
library. Where OfficeIMO is slower, it says why.

## Method

- **Build:** `master` at `e806eecee0`, Release, `net10.0`. XLBench used
  OfficeIMO.Core and OfficeIMO.Excel packed from that commit.
- **Host:** Apple M4 (10 cores), macOS 27.2.1, .NET SDK 10.0.404, runtime
  10.0.15 Arm64 RyuJIT, workstation concurrent GC, BenchmarkDotNet 0.15.8.
- **Job:** 3 to 10 warm-up and 5 to 15 measured iterations with the memory
  diagnoser. Each lane started only when the 5-minute load average was below 4,
  and every lane's libraries ran in one BenchmarkDotNet session.
- **Validity:** every lane checks its output or the values it read before
  timing (row totals, recalculated results, page counts, the complete text and
  table content, image bytes, conformance).
- **Gap:** OfficeIMO divided by the other library. Below 1.00, OfficeIMO is
  faster or allocates less. Differences of 10% or less are noise.
- **Threading:** BenchmarkDotNet reports wall time. The threading diagnoser
  shows that only the Excel lanes use more than one core; every PDF and Word
  figure is single-threaded except the parallel OnePDF lane, which is labelled.

## Excel

**Libraries:** ClosedXML 0.105.1, EPPlus 8.7.3 (non-commercial mode),
Open XML SDK 3.5.1, NPOI 2.8.1, MiniExcel 2.0.0, Sylvan.Data.Excel 0.5.8,
XLibur 0.901.0. XLBench's own checks pass for every library.

| XLBench scenario | OfficeIMO | Fastest other | Least-allocating other | Time gap | Alloc gap |
|---|---|---|---|---:|---:|
| Write.CreateAndSave (50,000 x 3) | 10.5 ms / 9.57 MB | Sylvan 23.6 ms | Sylvan 13.3 MB | 0.44 | 0.72 |
| Read.OpenAndReadAll (50,000 x 15) | 105.7 ms / 38.4 MB | Sylvan 188.0 ms | Sylvan 27.3 MB | 0.56 | 1.41 |
| Read.OpenAmendPropertiesAndSave | 0.088 ms / 0.311 MB | Open XML SDK 0.148 ms | Open XML SDK 0.341 MB | 0.59 | 0.91 |
| Read.OpenRecalculateAndSave | 528.0 ms / 225.5 MB | XLibur 842.4 ms | XLibur 308.2 MB | 0.63 | 0.73 |
| Edit.EditAndRecalculate | 3.82 ms / 2.21 MB | XLibur 4.41 ms | XLibur 2.44 MB | 0.87 | 0.91 |
| Insert.InsertColumnsAndRecalculate | 4.51 ms / 2.14 MB | XLibur 4.83 ms | XLibur 2.42 MB | 0.93 | 0.89 |
| Calc.ChangePricesAndRecalculate | 10.9 ms / 4.54 MB | XLibur 32.4 ms | XLibur 10.8 MB | 0.34 | 0.42 |
| Report.CreateStockReport | 3.73 ms / 2.75 MB | XLibur 4.14 ms | XLibur 3.00 MB | 0.90 | 0.92 |
| Template.FillTemplateAndSave | 9.36 ms / 4.86 MB | XLibur 11.2 ms | XLibur 6.90 MB | 0.83 | 0.70 |
| Sheets.OpenAndReadAllSheets | 46.1 ms / 9.35 MB | Sylvan 64.2 ms | Sylvan 21.6 MB | 0.72 | 0.43 |
| Mixed.WriteFormulaColumnAndSave | 91.0 ms / 31.5 MB | XLibur 175.2 ms | XLibur 94.0 MB | 0.52 | 0.33 |
| Mixed.WriteFormulaInlineAndSave | 21.0 ms / 14.4 MB | XLibur 155.4 ms | XLibur 94.0 MB | 0.14 | 0.15 |
| Mixed.WriteInsertRowAndSave | 78.3 ms / 29.8 MB | XLibur 109.9 ms | XLibur 64.8 MB | 0.71 | 0.46 |
| Mixed.WriteReadBackAndSave | 84.2 ms / 30.4 MB | XLibur 103.4 ms | XLibur 62.5 MB | 0.81 | 0.49 |
| Mixed.WriteStyledAndSave | 97.2 ms / 28.4 MB | XLibur 132.9 ms | XLibur 78.8 MB | 0.73 | 0.36 |

The streaming writer and reader (`OfficeIMO.Excel.Benchmarks`, 50,000 rows of
name, id, date and amount) against ExcelReader.NET 7.5.0, Sylvan,
ExcelDataReader 3.9.0 and SpreadCheetah 1.28.0:

| XLSX lane | OfficeIMO | Fastest other | Least-allocating other | Time gap | Alloc gap |
|---|---|---|---|---:|---:|
| Write | 4.12 ms / 10.1 MB | ExcelReader.NET 7.84 ms | ExcelReader.NET 9.01 MB | 0.53 | 1.12 |
| Read, plain names | 4.65 ms / 2.27 MB | ExcelReader.NET 6.33 ms | ExcelReader.NET 2.22 MB | 0.73 | 1.03 |
| Read, escaped names | 7.01 ms / 4.64 MB | ExcelReader.NET 10.5 ms | ExcelReader.NET 4.58 MB | 0.67 | 1.01 |
| Parse to objects | 5.50 ms / 4.56 MB | ExcelReader.NET 7.88 ms | ExcelReader.NET 4.51 MB | 0.70 | 1.01 |

On XLSB and XLS, OfficeIMO is within 2% of ExcelReader.NET on two reads and
faster on the rest, with allocation within 1% to 3%.

**Where OfficeIMO is slower or allocates more:**

- **OpenAndReadAll allocation.** About 20 MB of the 38.4 MB is the benchmark's
  own `ToString` of every number and date, which every library pays. Of
  OfficeIMO's remaining 18.6 MB, the input copy (5.5 MB) and the boxed `object`
  values (4.5 MB) come from the editable-document API. The streaming reader
  above avoids both.
- **CreateAndSave uses more cores, but less CPU.** OfficeIMO's Deflate encoder
  compresses regions in parallel. Measured separately with the same 50,000 x 3
  data, it takes 34.1 ms of CPU against Sylvan's 38.0 ms on all cores, and
  32.3 ms against 48.7 ms with `DOTNET_PROCESSOR_COUNT=1`.

## PDF reading

**Libraries:** PdfPig 0.1.15, iText 9.7.0, OnePDF 1.23.0, PDFium through
Docnet.Core 2.6.0, PdfOxide 0.3.78, Tabula 1.0.1. Text extraction uses 15
inputs: 1-, 20- and 100-page reports from five generators, pinned by hash.
Before timing, every case checks the page count, a page marker on each page, a
minimum text length and the scenario's required text and table fragments.

Text extraction (`PdfReadBenchmarks`). `OnePdf` reads one page at a time;
`OnePdfParallel`, its default, reads up to four pages at once.

| Input | OfficeIMO | Fastest single-thread other | OnePdfParallel | Least-allocating other | Time gap | Alloc gap |
|---|---|---|---|---|---:|---:|
| QuestPDF report, 100 pages | 22.6 ms / 18.4 MB | OnePdf 22.7 ms | 8.35 ms | OnePdf 15.1 MB | 1.00 | 1.22 |
| MigraDoc report, 100 pages | 15.6 ms / 12.7 MB | OnePdf 17.3 ms | 5.84 ms | OnePdf 9.49 MB | 0.90 | 1.34 |
| OfficeIMO report, 100 pages | 13.8 ms / 12.0 MB | OnePdf 18.0 ms | 6.44 ms | OnePdf 10.8 MB | 0.77 | 1.11 |
| iText report, 100 pages | 11.1 ms / 8.85 MB | OnePdf 15.1 ms | 5.84 ms | OnePdf 9.73 MB | 0.74 | 0.91 |
| PeachPDF report, 100 pages | 56.4 ms / 39.2 MB | PdfPig 41.5 ms | 40.9 ms | OnePdf 56.9 MB | 1.36 | 0.69 |
| 20-page inputs | 2.19 to 9.52 ms | | | | 0.84 to 1.25 | 0.63 to 1.24 |
| 1-page inputs | 0.18 to 0.47 ms | OnePdf 0.17 to 0.37 ms | | | 1.09 to 1.28 | 0.67 to 0.94 |

The report generators are QuestPDF 2026.5.0, PDFsharp-MigraDoc 6.2.4, iText,
PeachPDF and OfficeIMO.

**Parallel page reading.** The table above was measured when OfficeIMO read
one page at a time. It now reads up to four pages at once in documents of four
or more pages (`PdfLoadOptions.MaxDegreeOfParallelism`; 1 turns it off), for
`ExtractText` and the structured page extractors, and returns the same text.
A paired run on a second Apple M4 Mac mini (10 cores, same SDK and
BenchmarkDotNet settings), `master` against the change, gave:

| Input | One page at a time | Up to four pages | Allocated |
|---|---:|---:|---|
| OfficeIMO report, 100 pages | 13.7 ms | 4.97 ms | unchanged, 12.2 MB |
| QuestPDF report, 100 pages | 22.0 ms | 7.78 ms | unchanged, 18.1 MB |
| MigraDoc report, 100 pages | 15.3 ms | 5.66 ms | unchanged, 13.0 MB |
| iText report, 100 pages | 11.2 ms | 3.88 ms | unchanged, 9.1 MB |
| PeachPDF report, 100 pages | 57.8 ms | 30.5 ms | unchanged, 39.3 MB |
| 20-page inputs | 2.17 to 9.27 ms | 0.82 to 4.98 ms | unchanged |
| 1-page inputs | 0.18 to 0.47 ms | unchanged | unchanged |

Across all 15 inputs, PdfPig takes 0.73x to 1.87x OfficeIMO's time and
allocates 2.2x to 5.6x as much; iText takes 1.3x to 4.4x the time.

Whole-file extraction (`OfficeIMO.Pdf.Benchmarks.TextExtraction`, one warm
single-threaded worker per engine, two rounds in reversed order):

| Engine | Generated inputs, total ms (45 files) | Independent corpus, total ms (44 files) | Corpus files read |
|---|---:|---:|---|
| OfficeIMO `ExtractText` | 531 | 255 | 96 of 102 |
| PdfPig | 562 | 397 | 94 of 102 |
| PDFium | 876 | 472 | 94 of 102 |
| PdfOxide | 1,691 | 405 | 100 of 102 |

OfficeIMO's failures are password-encrypted files, which raise
`PdfPasswordRequiredException`. PdfOxide returns empty text for them. Median
text similarity against PDFium is 1.00 for every engine.

Table extraction (`PdfTableExtractionBenchmarks`) against Tabula on six inputs
with fully drawn grids (the Easy and Medium reports from PeachPDF, MigraDoc and
iText): OfficeIMO takes 0.61x to 0.92x the time and 0.30x to 0.43x
the allocation in all six cases.

**Lazy font programs.** Embedded TrueType programs are now decoded when a
page first needs a glyph from them rather than when the page's fonts are set
up, and text spans and baselines are collected without regrowing or copying
span lists. A paired run on the same Mac mini, `master` against the change
(load and `ExtractText`, four pages at once as above):

| Input | Before | After | Allocated before | Allocated after |
|---|---:|---:|---:|---:|
| 1-page inputs | 0.18 to 0.47 ms | 0.12 to 0.37 ms | 184 to 432 KB | 151 to 367 KB |
| 20-page inputs | 0.83 to 4.92 ms | 0.76 to 4.74 ms | 1.85 to 6.95 MB | 1.72 to 6.30 MB |
| OfficeIMO report, 100 pages | 5.00 ms | 4.81 ms | 12.1 MB | 11.4 MB |
| QuestPDF report, 100 pages | 7.72 ms | 7.54 ms | 18.1 MB | 16.7 MB |
| MigraDoc report, 100 pages | 5.36 ms | 5.35 ms | 13.0 MB | 11.7 MB |
| iText report, 100 pages | 3.88 ms | 3.84 ms | 9.05 MB | 8.46 MB |
| PeachPDF report, 100 pages | 30.2 ms | 29.7 ms | 39.3 MB | 35.0 MB |

One-page reads are now at or below OnePdf's 0.17 to 0.37 ms.

**Where OfficeIMO is slower:**

- **PeachPDF reports.** PeachPDF writes many very short text runs, and
  OfficeIMO returns one `PdfTextSpan` per run. Merging runs into fewer spans
  would change the span lists callers get back, so it is left as it is. The
  structured extractors draw the page once for these inputs: the cell fill pass
  is the only drawing walk.

## PDF generation

`PdfGenerationBenchmarks`: every page has a heading, narrative text and a
four-column table (Easy 1 page, Medium 20, High 100). The measured operation
includes layout, font embedding, compression and serialisation, and every
output is checked for page count and content.

| Scale | OfficeIMO | Fastest other | Others | Time gap |
|---|---|---|---|---:|
| Easy | 0.326 ms | MigraDoc 0.484 ms | OnePDF.Layout 1.02, QuestPDF 1.57, iText 2.43 ms | 0.68 |
| Medium | 8.95 ms | OnePDF.Layout 9.42 ms | MigraDoc 14.1, QuestPDF 20.9, iText 50.4 ms | 0.95 |
| High | 53.7 ms | OnePDF.Layout 52.3 ms | MigraDoc 84.0, QuestPDF 110.1, iText 253.4 ms | 1.03 |

Allocation per operation (a separate run with the memory diagnoser; QuestPDF's
figure leaves out what Skia allocates natively):

| Scale | OfficeIMO | MigraDoc | OnePDF.Layout | QuestPDF (managed) | iText |
|---|---:|---:|---:|---:|---:|
| Easy | 0.60 MB | 1.09 MB | 1.96 MB | 0.30 MB | 4.80 MB |
| Medium | 12.3 MB | 19.8 MB | 11.5 MB | 6.8 MB | 96.4 MB |
| High | 64.4 MB | 105.4 MB | 52.3 MB | 33.4 MB | 487.6 MB |

**Where OfficeIMO allocates more:** OnePDF.Layout allocates 12 MB less at
High. OfficeIMO checks by default that the saved document loses no text or
glyph paint, and runs that check during layout. The largest remaining items are
wrapped line segments (7.2 MB) and the text show commands (3.5 MB).

**miPDFlib 1.7.2** joined this lane later, in a separate session on the same
host, so its figures sit apart from the tables above. That session built
`bec41cb652`, the commit that adds this lane on top of `master` at
`af9b544272`, in Release for `net10.0`, and timed both libraries in it:

| Scale | OfficeIMO | miPDFlib | Time gap | OfficeIMO allocated | miPDFlib allocated |
|---|---:|---:|---:|---:|---:|
| Easy | 0.335 ms | 0.406 ms | 0.82 | 0.60 MB | 1.14 MB |
| Medium | 9.13 ms | 3.42 ms | 2.67 | 12.3 MB | 7.4 MB |
| High | 56.2 ms | 17.9 ms | 3.15 | 64.4 MB | 35.7 MB |

**Where OfficeIMO is slower than miPDFlib.** Neither library writes a structure
tree here, so both produce untagged output. Part of OfficeIMO's extra time
pays for features that are on by default. Each one was switched off in turn on
the High report, in a probe of the same scenario built from the same commit
(median of 15 runs; base 44.8 ms). Per-cell clipping has no public option, so
that run switched it off with a local change to the build; the others used
`AllowLoss`, `CompressContentStreams` and `TextShapingMode`:

| Feature | Time | Share | What it buys |
|---|---:|---:|---|
| Loss check | 10.9 ms | 24% | The save fails, or the report lists the loss, when any text or glyph ink would be clipped or a character can't be encoded. Switching it off (`AllowLoss`) also skips the per-cell ink proof. |
| Deflate | 2.5 ms | 6% | The file is 0.20 MB instead of 1.40 MB. |
| Per-cell clipping | 1.0 ms | 2% | Text that overflows a fixed-width cell can't paint over its neighbour. It also adds 24 KB to the file. |
| OpenType ligatures | 0.7 ms | 2% | The embedded font's "ti" ligature is applied in "Operational" and "deterministic", 600 times in the report, and each one carries an ActualText span so copied and extracted text still reads "ti". `TextShapingMode = LatinLigatures` turns it off; this report has no "fi", "fl" or "ff" for that mode to join. It adds 6 KB. |

The loss check breaks down further. A second run switched off one part at a
time (base 44.4 ms, `AllowLoss` 34.5 ms, so 9.9 ms in all):

| Part of the loss check | Time | What it does |
|---|---:|---|
| Encoding each painted segment for inspection | 3.3 ms | Selects the same glyphs and positions the paint will use, with a measurement copy of the options so inspection never changes the document. |
| Ink proof and paint geometry | 1.9 ms | Places each glyph's outline bounds against the cell or page clip, and walks full outlines only when the bounds don't settle it. |
| Text encoding and shaping checks | 1.1 ms | Checks each distinct text once for characters the font can't encode and shaping it can't apply. |
| The rest | 3.6 ms | Table cells laid out again instead of reused, the preflight before saving, and report bookkeeping. |

Inspection runs before paint and also sees lines that paint later drops, so it
can't take over the paint's encoded command, and paint can't take the
inspection's either: the paint encoding is what marks glyphs for the font
subset and records encoding warnings.

These runs switched one feature off at a time and none switched all four off
together. If the savings simply added up, the High report would take about
29.7 ms (44.8 ms less 15.1 ms), about 1.7 times miPDFlib's 17.9 ms. That is a
projection: the loss check and per-cell clipping both touch each cell's ink,
so their savings may overlap, and the probe's 44.8 ms base is lower than the
56.2 ms OfficeIMO took in the miPDFlib session. Applied to that figure, the same
savings leave about 41 ms, 2.3 times miPDFlib. The rest is layout. In a profile of the High report, preparing and
painting the 5,200 table cells takes about 16 ms, paragraph wrapping 6.5 ms
and headings 1.3 ms, and none of it shapes the same text twice. The per-page
operator counts are within 1% of miPDFlib's, so the time goes to work per
cell, not to extra output.

**Cached word widths and ink extents.** Layout now remembers the measured
width of each word that shaped without diagnostics, and the loss check
remembers each painted word's ink extents, so a word that appears again is
placed against the clip from those extents and walks its outlines only when
they don't settle it. The saved files are byte-identical. A paired run on the
Mac mini, `master` against the change:

| Scale | Before | After | Allocated before | Allocated after |
|---|---:|---:|---:|---:|
| Easy | 0.327 ms | 0.306 ms | 0.59 MB | 0.63 MB |
| Medium | 8.27 ms | 7.95 ms | 10.9 MB | 11.5 MB |
| High | 51.1 ms | 48.7 ms | 56.1 MB | 58.8 MB |

The caches cost 0.04 to 2.7 MB more allocation per document. At High, 86% of
width lookups and 78% of ink lookups hit. The remaining width misses, about
4,000 per document, are distinct strings shaped once. Closing the rest of the
gap to miPDFlib needs one text model shared across the document, so that a
table cell is measured and inspected once instead of in separate passes.

## Word

**Libraries:** NPOI 2.8.1, Open XML SDK 3.5.1 (`Minimal` writes only the
required parts; `Equivalent` writes the same parts as OfficeIMO),
OneDocument.Documents 1.0.0. Every lane re-checks its output.
The create rows were measured again on the same host after the Word table
row index and Word to PDF allocation changes; the other rows are from the
build above.

| Lane | OfficeIMO | Fastest other | Least-allocating other | Time gap | Alloc gap |
|---|---|---|---|---:|---:|
| Create paragraphs, 100 | 0.147 ms / 0.212 MB | SDK Minimal 0.070 ms | SDK Minimal 0.153 MB | 2.09 | 1.38 |
| Create paragraphs, 1,000 | 0.568 ms / 0.623 MB | SDK Minimal 0.649 ms | SDK Minimal 1.04 MB | 0.88 | 0.60 |
| Create paragraphs, 10,000 | 5.18 ms / 4.45 MB | SDK Minimal 9.29 ms | SDK Minimal 11.1 MB | 0.56 | 0.40 |
| Create report, 100 rows | 0.532 ms / 0.257 MB | SDK Minimal 0.365 ms | SDK Minimal 0.496 MB | 1.46 | 0.52 |
| Create report, 1,000 rows | 2.43 ms / 0.573 MB | SDK Minimal 3.76 ms | SDK Minimal 3.78 MB | 0.65 | 0.15 |
| Create with images, 10 | 1.19 ms / 2.62 MB | SDK 1.47 ms | SDK 1.20 MB | 0.81 | 2.19 |
| Create with images, 100 | 10.8 ms / 22.6 MB | OneDocument 15.9 ms | SDK 13.5 MB | 0.67 | 1.68 |
| Read paragraphs, 1,000 | 0.312 ms / 0.324 MB | OneDocument 0.329 ms | OneDocument 0.680 MB | 0.95 | 0.48 |
| Read paragraphs, 10,000 | 3.06 ms / 2.96 MB | OneDocument 2.86 ms | OneDocument 4.75 MB | 1.07 | 0.62 |
| Read tables, 1,000 rows | 1.80 ms / 1.78 MB | OneDocument 3.32 ms | SDK 4.93 MB | 0.54 | 0.36 |
| Replace and save, 1,000 | 0.527 ms / 0.592 MB | SDK 1.68 ms | SDK 1.06 MB | 0.31 | 0.56 |
| Fill template, 1,000 | 1.65 ms / 3.17 MB | SDK 1.85 ms | SDK 1.37 MB | 0.89 | 2.32 |

OfficeIMO's package reader reads 1,000 paragraphs in 0.177 ms, faster than any
other library's reader in this suite.

**Where OfficeIMO is slower or allocates more:**

- **Create paragraphs, 100 (2.1x) and report, 100 rows (1.5x).** This is the
  fixed cost of a complete document. OfficeIMO writes the same parts as the SDK
  `Equivalent` lane and takes 0.147 ms against its 0.304 ms for the paragraphs,
  and 0.532 ms against 0.609 ms for the report.
- **Images and template fill (1.6x to 2.3x the SDK's allocation).** The
  template lane calls the document-level `Replace` once per field, while the
  SDK lane fills every field in one pass.

## CSV

**Libraries:** Sep 0.17.1, Sylvan.Data.Csv 1.4.4, CsvHelper 33.1.0 and
34.0.0, ExcelReader.NET 7.5.0, RecordParser 2.3.0, FourLambda.Csv 1.1.0,
Dataplat.Dbatools.Csv 1.1.15 and LumenWorksCsvReader2 4.4.0, from
`OfficeIMO.Csv.Benchmarks` and `OfficeIMO.Csv.Benchmarks.Modern` at
`823ce251e9`. Every read lane checks each field it returns, and every write
lane reads its output back. Reads return every field as a string unless the
lane says otherwise. Where a lane runs in both suites, the table shows the
faster OfficeIMO figure and the best other library from either suite.

| Lane | OfficeIMO | Fastest other | Least-allocating other | Time gap | Alloc gap |
|---|---|---|---|---:|---:|
| Read generated, 50,000 x 10 | 3.80 ms / 20.8 MB | CsvHelper 34 4.21 ms | Sep 20.8 MB | 0.90 | 1.00 |
| Read generated, shared strings | 4.75 ms / 11.9 MB | CsvHelper 34 pooled 5.14 ms | Sep per-column pool 12.3 MB | 0.92 | 0.97 |
| Parse generated to objects | 7.76 ms / 16.8 MB | CsvHelper 34 10.6 ms | ExcelReader.NET 16.8 MB | 0.73 | 1.00 |
| Parse typed rows, 25,000 | 7.66 ms / 9.81 MB | Sep 11.1 ms | RecordParser 9.80 MB | 0.69 | 1.00 |
| Parse typed rows, 100,000 | 45.3 ms / 39.3 MB | Sep 53.5 ms | Sep 39.3 MB | 0.85 | 1.00 |
| Read MarkPflug 65K | 10.9 ms / 34.2 MB | CsvHelper 34 12.3 ms | Sep 34.2 MB | 0.89 | 1.00 |
| Read PackageAssets, plain | 18.7 ms / 45.7 MB | Sep 18.4 ms | Sep 45.7 MB | 1.02 | 1.00 |
| Read PackageAssets, quoted | 19.4 ms / 45.7 MB | Sep 21.7 ms | Sep 45.7 MB | 0.89 | 1.00 |
| Read PackageAssets, spaces and quotes | 27.2 ms / 61.2 MB | Sep 26.8 ms | Sep 61.2 MB | 1.02 | 1.00 |
| Write typed rows, 50,000 x 10 | 4.77 ms / 21.2 MB | CsvHelper 34 4.47 ms | CsvHelper 34 20.9 MB | 1.07 | 1.02 |

Writing objects, data readers and data tables (`CsvWriteComparisonBenchmarks`
and `CsvWriteModernBenchmarks`: quoted text, numbers and dates at 50,000 rows,
and 10,000 wide rows) is faster in every lane: quoted text 4.38 ms against
CsvHelper 34's 8.91 ms, numbers 4.14 ms against 5.69 ms, dates 3.75 ms against
5.95 ms and wide rows 2.50 ms against 3.00 ms. Allocation matches the others
when writing text. Writing UTF-8 to a stream, OfficeIMO allocates 2.5 to 4.5 KB per call, against 0.5 to 3 KB for
CsvHelper 34 and 2 KB for ExcelReader.NET.

**Where OfficeIMO is slower or allocates more:**

- **Typed writes (1.07x, 2% more allocation).** The difference is the
  benchmark's output `MemoryStream` growing to 8 MB for OfficeIMO's 5.8 MB of
  output. Writing to `Stream.Null` instead, the two writers take about the
  same time.
- **PackageAssets, plain and with spaces (1.02x).** Within run-to-run
  variation since the Arm64 reader builds its field masks with vector
  instructions; the quoted rows are 11% ahead.

## Not run

- Telerik and IronXL (licences), and DocX, whose licence forbids publishing
  benchmark results.
- The PDF corpus suites that download public files. The independent corpus in
  `Sources/OfficeIMO.TestAssets/Pdf/IndependentCorpus` was used instead.
