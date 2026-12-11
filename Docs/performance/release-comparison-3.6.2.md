# OfficeIMO 4.0 against 3.6.2

This compares the published 3.6.2 packages with `master` at `f4f52a13fe`
(4.0.0) on the read and write paths of every engine: Word, Excel, PowerPoint,
PDF, CSV, the Markdown and HTML conversions, Word and Excel to PDF, the
OfficeIMO.Reader handlers and the PSWriteOffice cmdlet workflows. The runner is
`Sources/Benchmarks/ReleaseComparison`; its README explains how to build both
sides and repeat the run. The raw numbers are in
`release-comparison-3.6.2-2026-12-11.json`.

## Method

Both sides run the same workload source. The 3.6.2 build references the NuGet
packages and selects the old call wherever the public API changed. Both read the
same fixture files, and before timing I checked that every lane reads back the
same output on both sides: paragraph, table and image counts, page counts, text
checksums, extracted words, CSV field checksums and cell totals. Word Compare is
left out because the 3.6.2 comparer marks none of the 20 changed paragraphs.

- Host: Apple M4 (10 cores), 24 GiB, macOS 27.2.1, .NET 10.0.15 Arm64,
  BenchmarkDotNet 0.15.8 in process, workstation concurrent GC. One-minute load
  under 4 before every class.
- Regular classes use BenchmarkDotNet's default job. Classes whose operations take
  hundreds of milliseconds or more run one invocation per iteration and stop at
  30 measured iterations.
- Peak memory is the maximum resident set size of a fresh process running the lane
  three times (`loop`, under `/usr/bin/time -l`), so it includes the runtime and
  JIT. The lanes I re-ran for this show four samples per side.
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
| Conversion.HtmlToMarkdown | 6.36 | 5.23 | 0.82× | 8.96 | 6.69 | 0.75× |
| Conversion.HtmlToWord | 341 | 61.13 | 0.18× | 640.3 | 88.0 | 0.14× |
| Conversion.MarkdownToHtml | 2.61 | 1.94 | 0.74× | 4.73 | 3.90 | 0.82× |
| Conversion.MarkdownToWord | 65.57 | 21.88 | 0.33× | 53.9 | 26.4 | 0.49× |
| Conversion.WordToHtml | 22.73 | 9.13 | 0.40× | 34.1 | 14.1 | 0.41× |
| Conversion.WordToMarkdown | 12.35 | 6.70 | 0.54× | 19.2 | 15.2 | 0.79× |
| Conversion.WordToPdf | 81.67 | 61.31 | 0.75× | 150.2 | 93.0 | 0.62× |
| ConversionLarge.ExcelToPdf | 1,159 | 824 | 0.71× | 1,271.0 | 913.9 | 0.72× |
| ConversionLarge.WordLargeToPdf | 6,029 | 2,985 | 0.50× | 5,591.9 | 3,601.2 | 0.64× |

### CSV

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Csv.Parse100k | 48.06 | 48.05 | 1.00× | 59.8 | 59.8 | 1.00× |
| Csv.Write100k | 41.09 | 43.02 | 1.05× | 60.2 | 60.6 | 1.01× |

### Excel

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Excel.OpenAndReadAll100k | 67.70 | 41.57 | 0.61× | 37.0 | 32.0 | 0.86× |
| Excel.OpenEditSave100k | 2,014 | 128 | 0.06× | 909.6 | 26.1 | 0.03× |
| Excel.Write100k | 71.70 | 45.76 | 0.64× | 53.5 | 41.5 | 0.78× |

### PDF

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Pdf.ExtractMarkdown | 111 | 56.20 | 0.50× | 91.8 | 46.3 | 0.50× |
| Pdf.ExtractTables | 21.47 | 9.33 | 0.43× | 28.0 | 16.3 | 0.58× |
| Pdf.ExtractText | 9.78 | 2.64 | 0.27× | 8.02 | 5.59 | 0.70× |
| Pdf.Generate | 45.75 | 22.57 | 0.49× | 61.2 | 25.2 | 0.41× |
| Pdf.MergeFive | 3.12 | 6.90 | **2.21×** ⚠ | 3.70 | 7.26 | **1.96×** ⚠ |
| Pdf.MergeTwo | 1.33 | 1.34 | 1.01× | 1.50 | 1.41 | 0.94× |
| PdfLarge.ExtractTextLarge | 98.25 | 24.96 | 0.25× | 79.3 | 55.4 | 0.70× |
| PdfLarge.GenerateLarge | 454 | 244 | 0.54× | 630.9 | 255.4 | 0.40× |

### PowerPoint

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| PowerPoint.CreateDeck | 13.60 | 3.01 | 0.22× | 15.1 | 5.46 | 0.36× |
| PowerPoint.OpenAndReadAll | 10.28 | 2.24 | 0.22× | 11.2 | 3.59 | 0.32× |
| PowerPoint.OpenEditSave | 12.50 | 2.03 | 0.16× | 11.2 | 3.12 | 0.28× |
| PowerPoint.ReplaceText | 13.78 | 2.24 | 0.16× | 13.8 | 3.33 | 0.24× |
| PowerPointLarge.CreateLargeDeck | 175 | 69.99 | 0.40× | 152.3 | 115.1 | 0.76× |
| PowerPointLarge.OpenAndReadAllLarge | 125 | 24.37 | 0.20× | 104.1 | 35.4 | 0.34× |

### Reader

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Reader.ReadExcel | 279 | 132 | 0.47× | 191.1 | 214.2 | **1.12×** ⚠ |
| Reader.ReadPdf | 127 | 68.42 | 0.54× | 116.7 | 70.9 | 0.61× |
| Reader.ReadPowerPoint | 16.52 | 5.44 | 0.33× | 20.4 | 8.83 | 0.43× |
| Reader.ReadWord | 13.84 | 5.55 | 0.40× | 23.4 | 11.9 | 0.51× |

### Word

| Scenario | 3.6.2 ms | 4.0 ms | Time ratio | 3.6.2 MB | 4.0 MB | Alloc ratio |
|---|---:|---:|---:|---:|---:|---:|
| Word.CreateImages | 9.73 | 7.27 | 0.75× | 8.16 | 8.00 | 0.98× |
| Word.CreateReport | 4.43 | 2.00 | 0.45× | 4.95 | 2.18 | 0.44× |
| Word.CreateTables | 60.69 | 29.51 | 0.49× | 47.8 | 25.5 | 0.53× |
| Word.FillTemplate | 1.38 | 0.56 | 0.41× | 2.29 | 0.69 | 0.30× |
| Word.FindAndReplace | 4.37 | 1.14 | 0.26× | 3.30 | 1.19 | 0.36× |
| Word.MailMerge | 0.67 | 0.33 | 0.50× | 1.04 | 0.72 | 0.69× |
| Word.OpenAndReadAll | 3.25 | 1.29 | 0.40× | 3.42 | 1.54 | 0.45× |
| Word.OpenEditSave | 3.84 | 1.06 | 0.28× | 2.70 | 0.76 | 0.28× |
| WordLarge.CreateLarge | 386 | 30.69 | 0.08× | 1,035.1 | 24.4 | 0.02× |
| WordLarge.OpenAndReadAllLarge | 121 | 39.84 | 0.33× | 71.9 | 50.5 | 0.70× |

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
| Excel.Write100k | 188 (187–211) | 209 (208–209) | **1.11×** ⚠ |
| PdfLarge.GenerateLarge | 168 (164–173) | 181 (180–182) | **1.08×** ⚠ |
| PdfLarge.ExtractTextLarge | 93 (92–94) | 96 (92–97) | 1.04× |

## Regressions

1. **PDF merge of five documents: 2.2× slower, 2.0× allocations.** 4.0 has no
   public call that merges a list of documents in one pass; `PdfDocument.Merge`
   is internal, so a caller chains `Append`. Each `Append` re-reads and rewrites
   everything merged so far: the allocation per step grows with the result (1.1,
   1.5, 1.9 then 2.3 MB for this 43-page report), so the cost is quadratic in the
   number of documents. Merging two documents is at parity (1.01× time, 0.94×
   allocations). Fix: a public multi-document overload of `Append` over the
   existing single-pass merge.
2. **Reader Excel: 1.12× allocations** (214 vs 191 MB), while 2.1× faster.
   Earlier profiling of this lane found the worksheet inspection parsing the
   worksheet tree and grid for metadata the Reader doesn't need, and the Reader
   hashing every chunk. I didn't profile it again here.
3. **Peak memory, Excel write at 100,000 rows: 1.11×** and **PDF generation at
   430 pages: 1.08×.** Both allocate far less in total (0.78× and 0.40×) and are
   faster (0.64× and 0.54×), so the higher peak is how long data stays alive, not
   how much is created. Not profiled.

CSV writing is 4.7% slower (41.1 vs 43.0 ms, errors under 0.15 ms), just under the
5% bar; CSV parsing is unchanged.

## Not regressions

- `WordDocument.AddTable(IEnumerable<object>)`, which `Add-OfficeWordTable` uses,
  is ahead of 3.6.2 end to end, but a trace shows most of its time in
  `GetOrCreateParagraph`, which reads `table.Rows` for every cell and so rebuilds
  the row list rows × columns times. The C# lanes don't use this overload.
- Running all PSWriteOffice workflows in one process made Word and PowerPoint
  look slower on 4.0 (Word 1.47×, PowerPoint 1.20× allocations). In separate
  processes both are ahead, and 3.6.2's PowerPoint lane alone allocates
  1,100 MB rather than 429 MB. A lane's cost depends on what earlier lanes left
  in caches and on the heap, so the table above uses one process per lane.
- PSWriteOffice from `master` builds its PowerShell 7 assembly for .NET 10 only,
  so it loads only in PowerShell 7.6 or later; 3.6.2 also loaded in 7.5. The
  manifest still declares PowerShell 5.1 as the minimum, which is true only for
  Windows PowerShell.
