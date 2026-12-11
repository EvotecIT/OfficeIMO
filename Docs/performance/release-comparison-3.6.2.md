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
  under 4 before every class.
- Regular classes use BenchmarkDotNet's default job. Classes whose operations take
  hundreds of milliseconds or more run one invocation per iteration and stop at
  30 measured iterations.
- Peak memory is the maximum resident set size of a fresh process running the lane
  three times (`loop`, under `/usr/bin/time -l`), so it includes the runtime and
  JIT. Excel write and large PDF generation show five samples per side.
- PSWriteOffice ran under PowerShell 7.6.6. Each workflow ran in its own process
  per version, three warm-ups and fifteen measured runs, two rounds with the
  order alternated. Times are medians averaged over the rounds; allocations are
  managed bytes per operation, including the PowerShell pipeline.

Ratios are 4.0 divided by 3.6.2, so below 1 means 4.0 is faster or allocates
less. A ⚠ marks a regression of 5% or more.

## Results

### Conversions

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Conversion.HtmlToMarkdown | 6.34 | 5.16 | 0.81× | 8.96 | 6.69 | 0.75× |
| Conversion.HtmlToWord | 381 | 60.56 | 0.16× | 640.3 | 88.0 | 0.14× |
| Conversion.MarkdownToHtml | 2.61 | 1.93 | 0.74× | 4.73 | 3.90 | 0.82× |
| Conversion.MarkdownToWord | 75.65 | 21.93 | 0.29× | 53.9 | 26.4 | 0.49× |
| Conversion.WordToHtml | 25.71 | 9.16 | 0.36× | 34.1 | 14.1 | 0.41× |
| Conversion.WordToMarkdown | 14.20 | 6.69 | 0.47× | 19.2 | 15.2 | 0.79× |
| Conversion.WordToPdf | 82.16 | 60.01 | 0.73× | 150.1 | 93.0 | 0.62× |
| ConversionLarge.ExcelToPdf | 1,164 | 818 | 0.70× | 1,271.1 | 912.8 | 0.72× |
| ConversionLarge.WordLargeToPdf | 5,937 | 2,980 | 0.50× | 5,592.4 | 3,599.8 | 0.64× |

### CSV

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Csv.Parse100k | 48.35 | 48.06 | 0.99× | 59.8 | 59.8 | 1.00× |
| Csv.Write100k | 41.32 | 34.82 | 0.84× | 60.2 | 60.5 | 1.01× |

### Excel

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Excel.OpenAndReadAll100k | 67.97 | 42.94 | 0.63× | 37.1 | 32.1 | 0.86× |
| Excel.OpenEditSave100k | 2,005 | 129 | 0.06× | 909.6 | 26.1 | 0.03× |
| Excel.Write100k | 60.54 | 45.13 | 0.75× | 53.5 | 41.5 | 0.78× |

### PDF

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Pdf.ExtractMarkdown | 112 | 56.21 | 0.50× | 91.9 | 46.3 | 0.50× |
| Pdf.ExtractTables | 21.32 | 9.28 | 0.44× | 28.0 | 16.3 | 0.58× |
| Pdf.ExtractText | 9.82 | 2.64 | 0.27× | 8.02 | 5.59 | 0.70× |
| Pdf.Generate | 49.25 | 22.62 | 0.46× | 61.2 | 25.2 | 0.41× |
| Pdf.MergeFive | 3.21 | 3.42 | **1.07×** ⚠ | 3.70 | 3.36 | 0.91× |
| Pdf.MergeTwo | 1.33 | 1.25 | 0.94× | 1.50 | 1.36 | 0.91× |
| PdfLarge.ExtractTextLarge | 98.25 | 24.69 | 0.25× | 79.3 | 55.4 | 0.70× |
| PdfLarge.GenerateLarge | 452 | 246 | 0.54× | 630.6 | 254.8 | 0.40× |

### PowerPoint

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| PowerPoint.CreateDeck | 13.73 | 2.98 | 0.22× | 15.1 | 5.46 | 0.36× |
| PowerPoint.OpenAndReadAll | 10.36 | 2.24 | 0.22× | 11.2 | 3.59 | 0.32× |
| PowerPoint.OpenEditSave | 12.58 | 2.03 | 0.16× | 11.2 | 3.12 | 0.28× |
| PowerPoint.ReplaceText | 13.85 | 2.24 | 0.16× | 13.8 | 3.33 | 0.24× |
| PowerPointLarge.CreateLargeDeck | 176 | 71.10 | 0.40× | 152.0 | 115.1 | 0.76× |
| PowerPointLarge.OpenAndReadAllLarge | 124 | 25.50 | 0.21× | 104.1 | 35.4 | 0.34× |

### Reader

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Reader.ReadExcel | 281 | 96.88 | 0.34× | 191.1 | 155.7 | 0.81× |
| Reader.ReadPdf | 128 | 68.49 | 0.54× | 116.7 | 66.6 | 0.57× |
| Reader.ReadPowerPoint | 16.03 | 5.46 | 0.34× | 20.3 | 8.41 | 0.41× |
| Reader.ReadWord | 14.01 | 5.23 | 0.37× | 23.3 | 10.6 | 0.45× |

### Word

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Word.CreateImages | 9.82 | 7.11 | 0.72× | 8.17 | 8.00 | 0.98× |
| Word.CreateReport | 4.38 | 1.92 | 0.44× | 4.95 | 2.18 | 0.44× |
| Word.CreateObjectTables | 101 | 18.10 | 0.18× | 76.0 | 16.1 | 0.21× |
| Word.CreateTables | 71.92 | 27.62 | 0.38× | 56.6 | 25.5 | 0.45× |
| Word.FillTemplate | 1.39 | 0.54 | 0.39× | 2.29 | 0.69 | 0.30× |
| Word.FindAndReplace | 4.33 | 1.12 | 0.26× | 3.30 | 1.19 | 0.36× |
| Word.MailMerge | 0.67 | 0.34 | 0.50× | 1.04 | 0.72 | 0.69× |
| Word.OpenAndReadAll | 3.26 | 1.28 | 0.39× | 3.42 | 1.54 | 0.45× |
| Word.OpenEditSave | 3.83 | 1.02 | 0.27× | 2.70 | 0.75 | 0.28× |
| WordLarge.CreateLarge | 387 | 31.48 | 0.08× | 1,035.1 | 24.4 | 0.02× |
| WordLarge.OpenAndReadAllLarge | 124 | 39.57 | 0.32× | 71.9 | 50.5 | 0.70× |

### PSWriteOffice workflows

| Workflow | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| ExcelExport10k | 127.36 | 106.59 | 0.84× | 47.03 | 45.20 | 0.96× |
| ExcelImport10k | 66.69 | 46.26 | 0.69× | 54.81 | 24.61 | 0.45× |
| CsvExport10k | 24.30 | 23.06 | 0.95× | 7.22 | 7.22 | 1.00× |
| CsvImport100k | 166.02 | 164.59 | 0.99× | 170.28 | 170.28 | 1.00× |
| WordReport | 44.41 | 37.43 | 0.84× | 21.09 | 11.22 | 0.53× |
| WordReadParagraphs | 12.14 | 3.83 | 0.32× | 1.87 | 0.41 | 0.22× |
| PowerPointDeck | 638.74 | 427.69 | 0.67× | 1102.32 | 523.13 | 0.47× |
| MarkdownReport | 60.41 | 38.09 | 0.63× | 23.88 | 22.20 | 0.93× |
### Peak resident memory

Only the lanes where 4.0 peaks higher are listed; every other large lane peaks at
the same level or lower (Excel open-edit-save 1,380 → 234 MiB, Word create at
1,500 pages 170 → 133 MiB).

| Scenario | 3.6.2 MiB | 4.0 MiB | Ratio |
|---|---:|---:|---:|
| Excel.Write100k | 185 (185–204) | 206 (206–206) | **1.11×** ⚠ |
| PdfLarge.GenerateLarge | 169 (161–170) | 178 (177–182) | **1.05×** ⚠ |
| PdfLarge.ExtractTextLarge | 93 (92–94) | 96 (92–97) | 1.04× |

## Regressions

The only remaining regression is peak resident memory on two large write lanes:
Excel write at 100,000 rows (1.11×) and PDF generation at 430 pages (1.05×).
Both allocate far less in total (0.78× and 0.40×) and are faster (0.75× and
0.54×). Measured with forced collections, 4.0 keeps less alive: 39 against
45 MiB after filling the Excel sheet and 45 against 66 MiB after saving it, and
for the PDF 43 against 42 MiB after building it but 7 against 12 MiB after
saving it. Because 4.0 allocates less, the garbage collector runs less often,
so finished documents from earlier iterations stay in generation 2 longer and
the process peaks higher. The difference is in collection timing, not in data
that 4.0 keeps.

`Pdf.MergeFive` shows 1.07× in this run, but the same builds measured 0.89× in
the separate merge run before it and 0.98× over five interleaved process pairs.
It is level with 3.6.2 within run-to-run variation, with 0.91× the allocations.

## Changes since the first run

- **PDF merge of five documents** was 2.2× slower because the runner chained
  `Append` once per document on 4.0, which rewrites the growing result each
  time. 4.0 already has `Append(IEnumerable<PdfDocument>)`, which merges the
  list in one pass. With both sides making one call the merge is level: 3.42
  against 3.21 ms in the BenchmarkDotNet run and 7.26 against 7.38 ms over five
  interleaved process pairs, with 0.91× the allocations.
- **Reader Excel** allocated 1.12× (214 MB). Chunk hashes now stream their
  input into SHA-256 instead of building it as strings, and the worksheet
  inspection the Reader runs keeps only cells with formulas, hyperlinks,
  comments or table membership. It now allocates 156 MB (0.81×) and is 2.9×
  faster. Hashes are unchanged for all 25,443 chunks of the Excel, Word, PDF
  and PowerPoint fixtures.
- **`WordDocument.AddTable(IEnumerable<object>)`** read `table.Rows` for every
  cell, rebuilding the row list rows × columns times. It now takes the rows
  once per table: `Word.CreateObjectTables` dropped from 74 to 18 ms and from
  45 to 16 MB (3.6.2: 101 ms, 76 MB).
- **CSV writing** was 1.05× slower with the same writer code as 3.6.2. 4.0 now
  sizes the output buffer from the first 64 rows before writing the rest:
  34.8 against 41.3 ms (0.84×). Allocation is 0.6% higher (60.55 against
  60.20 MB).

## Not regressions

- Running all PSWriteOffice workflows in one process made Word and PowerPoint
  look slower on 4.0 (Word 1.47×, PowerPoint 1.20× allocations). In separate
  processes both are ahead, and 3.6.2's PowerPoint lane alone allocates
  1,100 MB rather than 429 MB. A lane's cost depends on what earlier lanes left
  in caches and on the heap, so the table above uses one process per lane.
- PSWriteOffice from `master` builds its PowerShell 7 assembly for .NET 10 only,
  so it loads only in PowerShell 7.6 or later; 3.6.2 also loaded in 7.5. The
  manifest still declares PowerShell 5.1 as the minimum, which is true only for
  Windows PowerShell.
