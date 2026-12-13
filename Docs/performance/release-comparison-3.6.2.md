# OfficeIMO 4.0 against 3.6.2

This compares the published 3.6.2 packages with 4.0.0 (`master` at
`f4f52a13fe` plus the changes that close the gaps the first run found) on the read and write paths of every engine: Word, Excel, PowerPoint,
PDF, CSV, the Markdown and HTML conversions, Word and Excel to PDF, the
OfficeIMO.Reader handlers and the PSWriteOffice cmdlet workflows. The runner is
`Sources/Benchmarks/ReleaseComparison`; its README explains how to build both
sides and repeat the run. The raw numbers are in
`release-comparison-3.6.2-2026-12-12.json`.

## Method

Both sides run the same workload source. The 3.6.2 build references the NuGet
packages and selects the old call wherever the public API changed. Both read the
same fixture files, and before timing I checked that every lane reads back the
same output on both sides: paragraph, table and image counts, page counts, text
checksums, extracted words, CSV field checksums and cell totals. Word Compare is
left out because the 3.6.2 comparer marks none of the 20 changed paragraphs.
`Word.CreateObjectTables` fills ten 200-row tables from a list of objects, the
overload `Add-OfficeWordTable` uses. Both sides merge PDFs in one call:
`PdfDocument.Merge` on 3.6.2 and `Append(IEnumerable<PdfDocument>)` on 4.0.

- Host: Apple M4 (10 cores), 24 GiB, macOS 27.2.1, .NET 10.0.15 Arm64,
  BenchmarkDotNet 0.15.8 in process, workstation concurrent GC. One-minute load
  under 2 before every class.
- Regular classes use BenchmarkDotNet's default job. Classes whose operations take
  hundreds of milliseconds or more run one invocation per iteration and stop at
  30 measured iterations.
- Peak memory is the maximum resident set size of a fresh process running the lane
  three times (`loop`, under `/usr/bin/time -l`), so it includes the runtime and
  JIT. Each lane ran in five fresh processes per side; the table shows the
  median and the range. The three lanes the peak-memory change touches ran
  again in seven interleaved pairs of processes, 3.6.2 then 4.0, after that
  change.
- `master` at `f4f52a13fe` was measured with the same runner for the lanes this
  change touches, to show what each change did.
- PSWriteOffice ran under PowerShell 7.6.6. Each workflow ran in its own process
  per version, three warm-ups and fifteen measured runs, two rounds with the
  order alternated. Times are medians averaged over the rounds; allocations are
  managed bytes per operation, including the PowerShell pipeline.

Ratios are 4.0 divided by 3.6.2, so below 1 means 4.0 is faster or allocates
less. A lane is level only when the 99.9% confidence intervals of both sides
overlap; otherwise the ratio stands. A ⚠ marks a lane where 4.0 is slower and the
intervals don't overlap, or allocates 1% or more.

## Results

### Conversions

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Conversion.HtmlToMarkdown | 6.28 | 5.18 | 0.82× | 8.96 | 6.69 | 0.75× |
| Conversion.HtmlToWord | 340 | 60.05 | 0.18× | 640.3 | 88.0 | 0.14× |
| Conversion.MarkdownToHtml | 2.64 | 1.93 | 0.73× | 4.73 | 3.90 | 0.82× |
| Conversion.MarkdownToWord | 64.24 | 21.85 | 0.34× | 53.9 | 26.4 | 0.49× |
| Conversion.WordToHtml | 21.88 | 9.13 | 0.42× | 34.0 | 14.1 | 0.41× |
| Conversion.WordToMarkdown | 12.33 | 6.65 | 0.54× | 19.3 | 15.2 | 0.79× |
| Conversion.WordToPdf | 80.58 | 60.16 | 0.75× | 150.5 | 93.0 | 0.62× |
| ConversionLarge.ExcelToPdf | 1,154 | 802 | 0.69× | 1,271.0 | 913.2 | 0.72× |
| ConversionLarge.WordLargeToPdf | 5,846 | 2,943 | 0.50× | 5,592.5 | 3,600.1 | 0.64× |

### CSV

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Csv.Parse100k | 46.62 | 46.75 | 1.00× | 59.8 | 59.8 | 1.00× |
| Csv.Write100k | 40.52 | 33.76 | 0.83× | 60.2 | 48.4 | 0.80× |

### Excel

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Excel.OpenAndReadAll100k | 65.32 | 42.40 | 0.65× | 37.1 | 32.1 | 0.86× |
| Excel.OpenEditSave100k | 1,967 | 127 | 0.06× | 909.6 | 26.1 | 0.03× |
| Excel.Write100k | 59.90 | 45.07 | 0.75× | 53.5 | 41.5 | 0.78× |

### PDF

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Pdf.ExtractMarkdown | 109 | 55.79 | 0.51× | 91.9 | 46.3 | 0.50× |
| Pdf.ExtractTables | 21.20 | 9.33 | 0.44× | 28.0 | 16.3 | 0.58× |
| Pdf.ExtractText | 9.77 | 2.61 | 0.27× | 8.02 | 5.59 | 0.70× |
| Pdf.Generate | 43.73 | 23.06 | 0.53× | 61.2 | 25.2 | 0.41× |
| Pdf.MergeFive | 3.13 | 2.66 | 0.85× | 3.70 | 2.98 | 0.81× |
| Pdf.MergeTwo | 1.29 | 1.08 | 0.84× | 1.50 | 1.20 | 0.80× |
| PdfLarge.ExtractTextLarge | 96.38 | 26.73 | 0.28× | 79.3 | 55.4 | 0.70× |
| PdfLarge.GenerateLarge | 453 | 238 | 0.53× | 630.9 | 254.8 | 0.40× |

### PowerPoint

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| PowerPoint.CreateDeck | 13.06 | 2.89 | 0.22× | 15.0 | 5.46 | 0.36× |
| PowerPoint.OpenAndReadAll | 10.08 | 2.21 | 0.22× | 11.2 | 3.59 | 0.32× |
| PowerPoint.OpenEditSave | 12.37 | 2.01 | 0.16× | 11.2 | 3.12 | 0.28× |
| PowerPoint.ReplaceText | 13.63 | 2.22 | 0.16× | 13.8 | 3.33 | 0.24× |
| PowerPointLarge.CreateLargeDeck | 186 | 67.54 | 0.36× | 152.1 | 115.1 | 0.76× |
| PowerPointLarge.OpenAndReadAllLarge | 121 | 23.59 | 0.19× | 104.1 | 35.4 | 0.34× |

### Reader

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Reader.ReadExcel | 276 | 95.42 | 0.35× | 191.1 | 155.1 | 0.81× |
| Reader.ReadPdf | 125 | 66.79 | 0.53× | 116.6 | 66.5 | 0.57× |
| Reader.ReadPowerPoint | 16.00 | 5.33 | 0.33× | 20.3 | 8.41 | 0.41× |
| Reader.ReadWord | 13.51 | 5.22 | 0.39× | 23.3 | 10.6 | 0.45× |

### Word

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Word.CreateImages | 9.60 | 7.13 | 0.74× | 8.17 | 8.00 | 0.98× |
| Word.CreateReport | 4.26 | 1.93 | 0.45× | 4.95 | 2.18 | 0.44× |
| Word.CreateObjectTables | 100 | 18.37 | 0.18× | 76.0 | 16.1 | 0.21× |
| Word.CreateTables | 58.45 | 28.35 | 0.48× | 47.8 | 25.5 | 0.53× |
| Word.FillTemplate | 1.34 | 0.55 | 0.41× | 2.29 | 0.69 | 0.30× |
| Word.FindAndReplace | 4.25 | 1.12 | 0.26× | 3.30 | 1.19 | 0.36× |
| Word.MailMerge | 0.66 | 0.33 | 0.50× | 1.04 | 0.72 | 0.69× |
| Word.OpenAndReadAll | 3.22 | 1.28 | 0.40× | 3.42 | 1.54 | 0.45× |
| Word.OpenEditSave | 3.77 | 1.02 | 0.27× | 2.70 | 0.75 | 0.28× |
| WordLarge.CreateLarge | 384 | 30.54 | 0.08× | 1,035.1 | 24.4 | 0.02× |
| WordLarge.OpenAndReadAllLarge | 121 | 39.78 | 0.33× | 71.9 | 50.5 | 0.70× |

### PSWriteOffice workflows

| Workflow | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| ExcelExport10k | 140.12 | 132.49 | 0.95× | 47.01 | 45.28 | 0.96× |
| ExcelImport10k | 65.07 | 46.30 | 0.71× | 54.83 | 24.61 | 0.45× |
| CsvExport10k | 26.36 | 23.43 | 0.89× | 7.22 | 7.22 | 1.00× |
| CsvImport100k | 163.58 | 163.57 | 1.00× | 170.28 | 170.28 | 1.00× |
| WordReport | 43.91 | 27.21 | 0.62× | 21.20 | 10.07 | 0.48× |
| WordReadParagraphs | 10.09 | 3.77 | 0.37× | 1.88 | 0.41 | 0.22× |
| PowerPointDeck | 660.14 | 412.39 | 0.62× | 1102.42 | 523.56 | 0.47× |
| MarkdownReport | 59.58 | 34.59 | 0.58× | 24.41 | 22.27 | 0.91× |

### Peak resident memory

The three lanes that peaked higher on 4.0 in the first run, and the two that
are level. Every other large lane peaks lower, for example Excel open-edit-save
1,377 → 231 MiB, Word create at 1,500 pages 169 → 131 MiB and CSV write
127 → 106 MiB.

| Scenario | 3.6.2 MiB | `master` MiB | 4.0 MiB | Ratio |
|---|---:|---:|---:|---:|
| ConversionLarge.ExcelToPdf | 478 (452–483) | 503 | 430 (398–443) | 0.90× |
| Excel.Write100k | 206 (183–206) | 200 | 175 (175–182) | 0.85× |
| PdfLarge.GenerateLarge | 171 (162–178) | 178 | 155 (152–159) | 0.91× |
| PdfLarge.ExtractTextLarge | 92 (91–93) | | 94 (89–95) | 1.02× |
| ConversionLarge.WordLargeToPdf | 399 (384–404) | | 404 (396–413) | 1.01× |

`master` is the median of five processes before the peak-memory change. The
last two lanes overlap in range and are level.

## Regressions

None. Every lane is faster on 4.0 or level, every lane allocates the same or
less, and every large lane peaks lower or level.

## Changes since the first run

- **PDF merge of five documents** was 2.2× slower because the runner chained
  `Append` once per document on 4.0, which rewrites the growing result each
  time. The runner now uses `Append(IEnumerable<PdfDocument>)` on 4.0, which
  merges the list in one pass. Even so, the merge parsed the finished output
  back before returning it, to report its page count and security. It now reads
  the output back the first time the report or the read model asks for it, and
  checks the page count then. The merge takes 2.66 against 3.13 ms (0.85×) in
  the BenchmarkDotNet run and 6.44 against 7.31 ms over five interleaved
  process pairs, with 0.81× the allocations. `Pdf.MergeTwo` is 0.84×.
- **Reader Excel** allocated 214 MB on `master`, 1.12× of 3.6.2. Chunk hashes
  now stream their input into SHA-256 instead of building it as strings, and
  the worksheet inspection the Reader runs keeps only cells with formulas,
  hyperlinks, comments or table membership. It drops from 127 to 95 ms and from
  214 to 155 MB (3.6.2: 276 ms, 191 MB). Hashes are unchanged for all 25,443
  chunks of the Excel, Word, PDF and PowerPoint fixtures.
- **`WordDocument.AddTable(IEnumerable<object>)`** read `table.Rows` for every
  cell, rebuilding the row list rows × columns times. It now takes the rows
  once per table: `Word.CreateObjectTables` drops from 63.6 to 18.4 ms and from
  44.8 to 16.1 MB (3.6.2: 100 ms, 76.0 MB).
- **CSV writing** took 41.0 ms on `master` against 3.6.2's 40.5 ms, with the
  same writer code. `CsvDocument.ToString()` on an in-memory document now
  measures the text in 16K batches and writes it straight into the result
  string, so no growing buffer is kept or copied. It falls back to the regular
  writer if a value formats differently on the second pass. It now takes
  33.8 ms (0.83×) and allocates 48.4 against 60.2 MB, and the process peaks at
  106 MiB against 127 MiB on both 3.6.2 and `master`.

- **Peak memory** was higher on 4.0 for Excel to PDF (1.15×), Excel write at
  100,000 rows (1.10×) and PDF generation at 430 pages (1.06×).
  - The in-memory Excel package doubled one buffer as it grew and then copied
    it. It now grows in pooled one-megabyte chunks.
  - Parsed XML parts sized their node storage from a guess of one node per 40
    bytes and grew it while parsing; they now count the markup first.
  - Converting a sheet to PDF parsed the whole worksheet three times: to check
    for pivot tables, to read the header and footer, and for the grid. It skips
    the pivot check when the workbook has none, and the header, footer, page
    setup, print options and page breaks are read from the worksheet with its
    rows cut out.
  - Each PDF text run carried three nullable colors and about a dozen rarely
    used members. They now live in holders made only when a run uses them, so
    a plain run is about half the size.

  Over seven interleaved pairs the three lanes peak at 0.90×,
  0.85× and 0.91× of 3.6.2. Excel to PDF takes 2,134 against 2,545 ms and
  allocates 780 against 1,283 MB per operation; Excel write takes 128 against
  233 ms with 47 against 112 MB; PDF generation takes 1,277 against 1,457 ms
  with 256 against 637 MB.

## Not regressions

- The PSWriteOffice table runs each workflow in its own process. In one shared
  process a lane's cost depends on what earlier lanes left in caches and on the
  heap, which made Word and PowerPoint look slower on 4.0 when they are ahead
  on their own.
- PSWriteOffice from `master` builds its PowerShell 7 assembly for .NET 10 only,
  so it loads only in PowerShell 7.6 or later; 3.6.2 also loaded in 7.5. The
  manifest still declares PowerShell 5.1 as the minimum, which is true only for
  Windows PowerShell.
