# OfficeIMO.Excel.Benchmarks

`OfficeIMO.Excel.Benchmarks` is the benchmark harness for `OfficeIMO.Excel`. It measures representative workbook read, write, edit, package-size, and real-world feature workloads. It is not a runtime package.

## Generated tabular comparison

I use `ExcelReaderGeneratedBenchmarks` for 50,000 rows with a unique name,
integer ID, date and double. OfficeIMO, ExcelReader.NET, Sylvan and ExcelDataReader
read the same file for each of XLSX, XLSB and XLS. Every read materializes the
name and consumes the three typed values; the object-parsing methods separately
compare `RowsAs<T>` with `ExcelParser<T>`. Setup checks every value and header;
measured reads verify the row count and a checksum over every value.
`EscapedNames` selects either `Name 123` or `Name <123> & "quoted" 'apostrophe'`.
I measure both profiles independently, including the owned strings each returns.

I use `ExcelReaderGeneratedZipPrefetchBenchmarks` to include the optional
decompression-prefetch reader on XLSX and XLSB. It runs the same plain and
escaped-name scans through the ordinary OfficeIMO reader and both ExcelReader.NET
options, with ZIP checksum verification enabled. Setup checks every field and
header before timing; each scan still verifies the complete row count and checksum.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelReaderGeneratedZipPrefetchBenchmarks*" --inProcess --warmupCount 12 --iterationCount 12 --iterationTime 250 --unrollFactor 1 --outliers DontRemove
```

I use `ExcelOrderedParallelComparisonBenchmarks` for complete, ordered typed
reads of the same 50,000-row XLSX and XLSB inputs, including escaped names.
OfficeIMO enables schema inference so column types permit parallel mapping.
Each library receives a requested degree of one or four through its public API;
these settings have different producer and worker counts. Setup checks every
field and source order, and each measured read checks the complete row count
and checksum. ZIP checksum validation keeps its default setting.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelOrderedParallelComparisonBenchmarks*" --inProcess --warmupCount 12 --iterationCount 12 --iterationTime 250 --unrollFactor 1 --outliers DontRemove
```

`ExcelReaderGeneratedXlsxWriteBenchmarks` compares complete in-memory XLSX
packages from OfficeIMO, ExcelReader.NET and SpreadCheetah.
`ExcelReaderGeneratedWriteBenchmarks` covers XLSB and XLS. I retain both the typed
`CreateWriter(format, ...)` callback and the existing `WriteData` plus `Save` route
as separate OfficeIMO lanes. The typed lane writes XLSX without cell references
and XLS text inline, so it does less work than `WriteData` plus `Save`;
`OfficeIMO_MatchingWriteData` runs the typed writer with references and the XLS
shared-string table, which is the lane to compare `WriteData` against. Generation is included
for each writer, while preflight validation is outside timing: I reopen each
output with ExcelDataReader and the strict OfficeIMO reader. The XLS lane also
requires the BIFF8 Index/DBCell structure. A failed preflight stays visible as
an unavailable timing, without ranking invalid output against a valid package.

`ExcelWriterOptionsComparisonBenchmarks` adds complete XLSX and XLSB writes from
that same generated source, with serial, compression-prefetch and parallel-record
methods labelled separately. The parallel methods use one or eight batches in
flight, with 8,192 rows per batch. Every method finalizes the package and returns
its bytes; setup validates every output through the same independent reader.
Generation and the final byte-array copy are included in each measurement.

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelWriterOptionsComparisonBenchmarks*" --inProcess --warmupCount 12 --iterationCount 12 --invocationCount 16 --unrollFactor 1 --outliers DontRemove
```

For CPU sampling I use `--profile-native-generated-write xlsb 600` (or `xls`).
This .NET 10 entry point runs the same complete 50,000-row writer workload,
validates before and after sampling, and avoids benchmark report generation in
the traced process. I use BenchmarkDotNet for timings and allocations.

The .NET 10 lanes use the published MIT ExcelReader.NET 7.4.1 package. The .NET 8
comparisons retain their last compatible pin and are a separate version cohort.
These generated lanes run on .NET 10:

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelReaderGenerated*" --inProcess --warmupCount 8 --iterationCount 12 --invocationCount 4 --unrollFactor 1 --outliers DontRemove
```

For before/after reader comparisons I set `OFFICEIMO_EXCEL_GENERATED_INPUT` to a
read-only corpus directory containing `generated-four-columns-50000.xlsx`,
`.xlsb` and `.xls`, and retain each file's SHA-256 and producer revision with the
results. This keeps changes to the writer from changing the reader's input.
The escaped profile requires `generated-four-columns-escaped-50000` with the
same extensions for the selected formats. Missing pinned inputs fail setup.
Without that variable, setup generates and cleanup deletes its own fixtures.
Read and object-parse methods form separate BenchmarkDotNet categories.

Each participant's consumption loop has its own value-type generic instantiation
and no-inline boundary, so its call sites collect a separate JIT profile. The
same loop bodies perform the validation and checksums for every reader. Keep
baseline and candidate harness bytes identical when comparing engine revisions.

Raw UTF-8 span access is different work from returning owned strings. I compare
materialized values here; the resulting allocation includes those strings.

`--prepare-generated-inputs <directory>` creates the validated fixed corpus
before I set `OFFICEIMO_EXCEL_GENERATED_INPUT`. `--profile-generated-xlsx
read|parse|prepare <iterations> [escaped]` repeats one operation for an external
profiler. `--profile-xlbench-shape <scenario> <iterations> --cpu-only` leaves
allocation observation disabled during CPU profiling.

`MarkPflug65KXlsxBenchmarks` consumes the same fourteen typed sales columns for
each library, including the XLibur 0.800.0 loaded-workbook lane. Separate methods
measure loaded OfficeIMO documents, memory inputs, prefetch and string interning;
their names identify the options used. Every method validates the row count and
the checksum over all typed values.

`OfficeIMO` and `OfficeIMO_Prefetch` request `NumericAsDecimal = true`.
`OfficeIMO_DefaultNumbers` and `OfficeIMO_DefaultNumbers_Prefetch` retain the
default double-valued cells. Both numeric modes use `GetDecimal` for the five
monetary columns and contribute the same complete typed observation.

The XLSX and XLSB comparisons also include Excel-PRIME 5.2610.18 (MIT). Its
default managed forward reader and `ExcelCellStyle` conversion option are
separate lanes. Both read all fourteen columns and normalize numeric cells
through the same IEEE-to-decimal conversion as the other readers. Every row
and workbook is disposed within the operation. These lanes do not use a native
inflater plugin or retain an extracted sheet between operations.
`--validate-prime-readers` runs the four complete PRIME observations once without
collecting timings; it uses the same fixed expectations as the measured methods.

The XLSX sales comparison includes HypeLab.IO.Excel 1.0.7 and HypeLab.IO.Core
1.0.6 (MIT). Each operation calls `ExtractSheetData` on the file with its default
validation options, then consumes all fourteen typed columns from the returned
string rows. Numeric strings pass through the same IEEE-to-decimal conversion;
extracted rows are not reused between operations. `--validate-hypelab-reader`
checks the complete observation once on either .NET target without timings.

The XLSX, XLSB and XLS sales comparisons and `ExcelDataReaderWriteBenchmarks`
include OneDocument 1.0.0 (`RecursiveAI.OneDocument.Spreadsheets`, MIT or
Apache-2.0). The package targets only .NET 10, so these lanes compile only for
`net10.0`. The read lanes use its forward-only cursors (`XlsxStreamReader`,
`XlsbStreamReader`, `XlsStreamReader`) and consume all fourteen typed columns,
with numeric cells passed through the same IEEE-to-decimal conversion. The write
lane streams the same `DbDataReader` through `XlsxStreamWriter` with its default
options (shared strings, fastest deflate) and passes the same untimed output
validation as the other writers.

`ExcelWideLoadedReadBenchmarks` is a supplemental 10,000-by-150 presence scan,
separate from XLBench's published scenarios. Both APIs include headers and must
find all 1,500,000 cells. `--prepare-xlbench-inputs <directory>` creates the
neutral-producer read files once; `OFFICEIMO_XLBENCH_INPUT` pins that directory
for subsequent runs. Input preparation refuses to overwrite existing files.
BenchmarkDotNet's full JSON export retains the measurements and allocations.

`ExcelRawReadStageBenchmarks` locates XLSX preparation and row-delivery costs.
It reuses the generated comparison's full value preflight and pinned-input
setting. Each operation batches 32 readers; the delivery method prepares them
outside timing and checks the ordinary row checksum while consuming them:

```sh
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelRawReadStageBenchmarks*" --inProcess --warmupCount 8 --iterationCount 32 --invocationCount 1 --unrollFactor 1 --outliers DontRemove
```

This diagnostic keeps 32 prepared readers alive at once. Its phases do not add
exactly to the complete read, and its memory profile is not a parity comparison.
I use the complete generated lanes for performance acceptance.

## Text export

`ExcelTextWriteBenchmarks` writes complete XLSX packages containing 1,000
two-column rows with short or long strings, Unicode, sparse XML escapes, and dense markup.
OfficeIMO and SpreadCheetah receive the same table. Setup reopens each package
with ExcelDataReader, compares every cell, rejects extra rows, and records
package bytes. The timed operation includes reader construction, serialization,
compression, and package finalization; fixture creation and validation are outside it.
This comparison uses compact exports without shared strings or explicit cell
references. `ExcelDefaultTextWriteBenchmarks` measures the same fixtures with
the bounded writer with inline text and explicit cell references.
Keep those profiles separate when comparing results.

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelTextWriteBenchmarks*" --priority Normal --invocationCount 16 --unrollFactor 1 --warmupCount 8 --iterationCount 16 --launchCount 1 --outliers DontRemove
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter "*ExcelDefaultTextWriteBenchmarks*" --priority Normal --invocationCount 16 --unrollFactor 1 --warmupCount 8 --iterationCount 16 --launchCount 1 --outliers DontRemove
```

Use topology-derived `--affinityMasks` on Windows to compare cache domains
separately. The 2026-09-07 measurement
records the XML escaping improvement, package sizes, and remaining long-text cost.
The 2026-09-08 measurement
records writer buffering and reader allocation results, including ordinary defaults.

## Public scenario shapes

`--compare-xlbench-shapes` compares OfficeIMO with the plain Open XML SDK on the workload shapes of the
[XLBench](https://github.com/jafin/XLBench) scenarios: write, read all, 20 sheets, report, edit, insert,
calc, template and properties, plus read-while-writing, wide-read, edited-read and edited-sheets-read, which time reads of a workbook with unsaved cells, of a sheet too wide for one buffered chunk, and of an edited package. Source workbooks are built with ClosedXML outside measurement.
Number and stock values are deterministic stand-ins with the same dimensions. Before timing, one saved workbook from each
implementation is reopened with the SDK and ClosedXML, passes `OpenXmlValidator` and has its scenario content checked.
`read-all` materializes 750,000 logical cell values, including styled dates and uncached formula text,
and converts them to invariant text on both paths. Before timing, a ClosedXML preflight checks every
value, row and column; each measured pass checks the cell count and text-length checksum.
The same validated scan runs through BenchmarkDotNet as `ExcelLoadedValueReadBenchmarks`.
`read-all-text` reads the same workbook through the forward-only reader's `GetStoredText`, which returns
shared-string text and the raw value text of numbers and date serials without formatting dates, so it does less
work than `GetString`; the SDK lane reads the same stored text from each cell. Before timing, both lanes must agree on every cell.
`edit` and `insert` follow XLBench by not saving on the OfficeIMO side; `edit-save` and `insert-save` include the save.
`calc` has no SDK column because the SDK has no calculation engine; its saved workbook is checked against every order's net and category and the grand total computed in C#.

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --compare-xlbench-shapes 9 2
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --compare-xlbench-shapes 15 3 report,edit
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --profile-xlbench-shape report 10
```

The arguments are measured iterations, warmup iterations and an optional scenario list. Times and
allocations are medians. `--profile-xlbench-shape` runs one scenario for OfficeIMO alone and prints sampled allocations by type.
`sales_template.xlsx` is the Excel-authored template from XLBench, copyright (c) 2026 Jason Finch, used under the MIT License.

## Run benchmarks

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj
```

Filter a class:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter *ExcelWriteBenchmarks*
```

Measure worksheet copy fast paths:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter *ExcelWorksheetCopyBenchmarks*
```

## Large typed reads

`ExcelLargeTypedReadBenchmarks` reads generated workbooks with 25,000, 250,000,
and 1,000,000 rows. Each row contains an integer, decimal, date/time, and boolean.
Setup validates every header and typed value with the selected reader. The timed
operation opens the file, reads all four fields from every row, checks the resulting
count and checksum, and disposes the reader. `ExcelLargeTypedFirstRowBenchmarks`
measures OfficeIMO's first-row operation separately. Workbook
generation and full preflight validation are outside the timed operation.

```powershell
$env:OFFICEIMO_BENCHMARK_DATA = './Ignore/Benchmarks/large-typed-read-fixtures'
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelLargeTypedReadBenchmarks*' '*ExcelLargeTypedFirstRowBenchmarks*' --priority Normal --warmupCount 8 --iterationCount 8 --invocationCount 1 --unrollFactor 1 --outliers DontRemove --artifacts ./Ignore/Benchmarks/large-typed-read
```

The fixtures use `ExcelDocument.CreateWriter(...).WriteTable` with explicit cell references and
without shared strings. Cleanup removes the generated files. These cases exercise
the indexed reader and its larger-sheet fallback, including opening costs.
Readers perform different amounts of whole-worksheet validation before returning
a row, so the first-row lane contains only OfficeIMO. Use full scans for the
completed-row comparison, and keep cold versus warmed
allocation and sampled process memory separate.

## Native binary model loads

`ExcelNativeBinaryModelReadBenchmarks` loads a generated 20,000-row XLS and XLSB
workbook into OfficeIMO's full-fidelity workbook models (`LegacyXlsWorkbook` and the
XLSB workbook model). These are the compound-file, BIFF8 and BIFF12 record paths behind
opening, editing and converting a binary workbook; the tabular readers measured
elsewhere stream cells without building a model. Setup writes each workbook with
OfficeIMO's native writer. Every timed load checks the cell count and a numeric
checksum. Compare the `Allocated` column across changes to these readers.

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelNativeBinaryModelReadBenchmarks*' --artifacts ./Ignore/Benchmarks/native-binary-model-read
```

## Worksheet preparation

`ExcelWorksheetPreparationBenchmarks` measures OfficeIMO's public XLSX reader
with a correct dimension, an absent dimension, or a stale narrow dimension.
The first row is `["Id", "Value", DBNull]`; ordinary numeric rows use A/B, and
the final row uses A/C, returning `[id, DBNull, value]`. The complete width is
three even when the initial header or dimension suggests two columns.
All cases use `HasHeaderRow=false` and raw object-schema columns.
The timed reader opens an in-memory package, so filesystem I/O is outside this lane.

`OpenThroughFirstRow` opens, consumes all three header fields and disposes the
reader. `FullScan` opens, consumes every field, verifies the ordered checksum
and row count, and disposes it. Each method has deflated/stored worksheet XML
and prefetch off/on parameters. Compare before/after within the same method
and parameter combination; these operations perform different amounts of work.

Setup validates the Open XML package, relationships, physical coordinates,
every field/type/null, row order/count and raw schema. Generation and complete
qualification are outside timing. ZIP timestamps and entry ordering are fixed;
setup records the package SHA-256 and each inflated part's size/hash. Check
those identities when pairing builds, including across runtime versions.
Fixtures remain in memory and cleanup releases them.

The default is 25,000 data rows and 24 cases. `OFFICEIMO_TYPED_BENCHMARK_ROWS`
accepts one size for this lane to keep the matrix bounded.

Set `OFFICEIMO_WORKSHEET_BENCHMARK_MARKUP` to `MixedPrefixValues` for valid
mixed-prefix value markup; `Canonical` is the default. Setup checks every field
and confirms XML fallback against an indexed canonical control before measurement.
For the four correct-dimension fallback cases with prefetch disabled, filter with
`*ExcelWorksheetPreparationBenchmarks*Dimension: Correct*EnableWorksheetPrefetch: False*`.

```powershell
$env:OFFICEIMO_TYPED_BENCHMARK_ROWS = '25000'
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelWorksheetPreparationBenchmarks*' --priority Normal --warmupCount 8 --iterationCount 8 --invocationCount 1 --unrollFactor 1 --outliers DontRemove --artifacts ./Ignore/Benchmarks/worksheet-preparation
```

## Formatted report layout

`ExcelFormattedReportBenchmarks` writes a report sheet cell by cell: text rows
with one filled, bold status cell per row, a table, a frozen header, a width and
wrapped text for every column, a fixed 42 point height for every data row, page
setup, and an in-memory save. `WriteValidatedFormattedReport` also validates the encoded package before committing it. `StyleInBatch` runs the row writes and styling
inside `ExcelSheet.Batch`, which resolves repeated cell formats once and saves
the stylesheet once. Setup validates every cell value and wrap setting, status-cell fonts and fills, row order and heights, the table/filter range and the saved page setup. Compare the two `StyleInBatch` values
at the same `RowCount`; time that grows faster than the row count points at a
layout setter that rewrites the worksheet or stylesheet on every call.

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelFormattedReportBenchmarks*' --priority Normal --warmupCount 2 --iterationCount 6 --invocationCount 1 --unrollFactor 1 --outliers DontRemove --artifacts ./Ignore/Benchmarks/formatted-report
```
## Formula recalculation

`ExcelFormulaRecalculationBenchmarks` recalculates every formula of a
2,000-order report: per-row arithmetic, `IF`, a cross-sheet `VLOOKUP`,
`ROUND`, `IFERROR(INDEX(…,MATCH(…)))`, text concatenation, and four sheet totals
(`SUM`, `COUNTIF`, `AVERAGE`, `MAX`). The `ConditionalTotals` shape adds a
`SUMIFS` per row over the whole order column, which makes the pass quadratic in
the row count. OfficeIMO, ClosedXML and EPPlus each load the same workbook once,
outside timing, and recalculate it in full per invocation, so the lane measures
parsing, dispatch and reference resolution rather than package loading. Setup
compares the totals, a per-row column and a text result from every engine with
values computed from the input rows. EPPlus runs only when it is enabled, as
described under [Library comparison](#library-comparison).

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelFormulaRecalculationBenchmarks*' --priority Normal --warmupCount 3 --iterationCount 10 --artifacts ./Ignore/Benchmarks/formula-recalculation
```

## Numeric XML result shapes

`ExcelNumericXmlReadBenchmarks` exercises numeric decoding through DataReader
object values, DataReader typed getters, rectangular arrays and chunks, DataTable,
and materialized or streamed typed objects. It uses 2,500 and 25,000 rows with both
`NumericAsDecimal` settings. The worksheet uses UTF-16 so the streaming XML
fallback can be measured independently of the indexed reader's size boundary.
The `Coordinates` parameter covers explicit references, omitted row indices,
and omitted row and cell indices using the same numeric values.
Setup checks every header, value, row count, and numeric result type. Each timed
operation opens, consumes, and disposes its result, checking the row count and
aggregate value. Generated fixtures are deleted during cleanup.
Typed-object lanes validate every integer ID and decimal amount after mapping;
range chunks also validate their starting coordinates and width. Compare builds
within one lane because these APIs construct different result objects.

`ReadRowCount` selects a prefix for arrays, chunks, tables, and typed-object
projections; zero selects every data row. This distinguishes full-sheet reads
from small selections that must scan later physical rows for replacements.
`ExcelReadBenchmarks` also returns checked DataTable row counts for its mixed
sales fixture through the `DataTableCount` category. Setup validates every field
and header before these measurements, and each operation materializes and
disposes the complete table.

`ExcelDataTableRowShapeBenchmarks` reads 1,000-row object-column tables at widths
8 and 65. It covers mixed numeric, Boolean and text cells, missing rows and
cells, reversed physical row order, and a later row that replaces an earlier row. Setup checks every
value, scalar type and column name; timed reads check the complete table shape.

The `TypedDataReader` lane consumes integer IDs and decimal amounts without
boxing them in the timed loop. Setup also checks object values after typed access
so allocation improvements preserve the canonical numeric result types.
`UsedRange` includes range discovery and reads its headers and data; `Range`
reads an explicit rectangle. Keep those operations separate when interpreting
scan costs.

`ExcelUsedRangeDiscoveryBenchmarks` measures only `GetUsedRangeA1`, without
materializing cells afterward. Dense and sparse 2,500/25,000-row worksheets use
explicit or omitted row indices. Setup checks the generated coordinate counts;
every operation validates the exact discovered bounds. This lane exposes
allocation costs that a subsequent full read can otherwise hide.

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelNumericXmlReadBenchmarks*' --priority Normal --warmupCount 24 --iterationCount 12 --invocationCount 4 --unrollFactor 1 --outliers DontRemove --artifacts ./Ignore/Benchmarks/numeric-xml-read
```

This OfficeIMO-only lane supports before/after comparisons within each API and
number mode. The result shapes have different allocation contracts, so they do
not form a ranking against one another.

## String decoding

`ExcelLegacyXlsStringReadBenchmarks` reads 5,000 four-column BIFF8 rows through
the public XLS data reader. `Cells` selects compressed (Latin-1) or UTF-16 inline
LABEL cells, cached formula STRING results, or LABELSST references to 512
6,000-character shared strings that continue across CONTINUE records. OfficeIMO's
writer does not produce these records, so `LegacyXlsBenchmarkWorkbook` builds the
BIFF8 stream and a minimal compound file around it. `Access` reads each value with
`GetString` or copies it with `GetChars` in 16-character chunks. Setup proves that
the XLS fast path opens the workbook and checks every string through both access
forms; each operation checks the row count and a checksum over every value.

`ExcelUtf8InlineTextReadBenchmarks` reads 20,000 unique three-line inline strings
from a UTF-8 worksheet. `LineEndings` writes literal CRLF or LF. Both deliver the
same LF-normalized strings, so LF is the control for line-ending normalization.
`ImplicitRows` omits row references but keeps cell references, so the reader infers
each row's index from its first cell. Setup checks every string and index.

```powershell
dotnet run -c Release -f net10.0 --project ./Sources/OfficeIMO.Excel.Benchmarks -- --filter '*ExcelLegacyXlsStringReadBenchmarks*' '*ExcelUtf8InlineTextReadBenchmarks*' --inProcess --warmupCount 3 --iterationCount 10 --outliers DontRemove --artifacts ./Ignore/Benchmarks/string-decoding
```

These are OfficeIMO-only before/after lanes; compare builds within one parameter
set.

## Snapshot and profile artifacts

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --snapshot .\artifacts\benchmarks\officeimo.excel.snapshot.json
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- write-profile --rows 25000
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- read-profile --rows 2500
```

On Windows, use a machine-specific affinity mask to keep sequential and
parallel read-policy comparisons inside the intended CPU/cache domain. Repeat
with every domain and with all intended processors; the JSON records the mask,
logical processor count, and GC mode.

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- read-profile .\Ignore\Benchmarks\excel-read-ccd0.json --rows 25000 --warmup 5 --iterations 10 --affinity 0xFFFF
```

On an AMD Ryzen 9 9950X3D2, use `0xFFFF` and `0xFFFF0000` to measure the two
complete 16-logical-processor cache domains separately. A mask such as `0x1`
measures one logical processor and is not a substitute for a domain-constrained
parallel run.

Affinity masks are topology-specific. Do not copy the example to another
machine without deriving its CPU sets and cache domains first.

### Dated read-policy snapshot (2026-08-08)

This 25,000-row, eight-column local .NET 8 profile used workstation GC, three
warmups, seven measured samples, and the Windows High performance power plan on
an AMD Ryzen 9 9950X3D2. It measured both 16-logical-processor L3 domains
separately (`0xFFFF` and `0xFFFF0000`). Values are medians in milliseconds.

The final candidate assemblies were SHA-256
`78D36A3BBAB93B013F17768F6D1302260532F9FD6058A32D9F766A72B6B76C61`
for `OfficeIMO.Excel.Benchmarks.dll` and
`5A88E63D531FC7725DAD42EC23E2B04CF2F8218FDA030EA948E1544AA6C8C919`
for `OfficeIMO.Excel.dll`.

| API | Affinity | Automatic | Sequential | Forced parallel |
| --- | --- | ---: | ---: | ---: |
| `ReadObjects` dictionaries | L3 domain 0 | 39.70 | 42.61 | 40.33 |
| `ReadObjects` dictionaries | L3 domain 1 | 40.05 | 40.29 | 40.57 |
| `ReadObjectsAs<T>` | L3 domain 0 | 28.69 | 45.29 | 35.57 |
| `ReadObjectsAs<T>` | L3 domain 1 | 25.06 | 43.84 | 33.09 |
| `ReadRange` | L3 domain 0 | 27.16 | 25.35 | 25.42 |
| `ReadRange` | L3 domain 1 | 25.48 | 25.25 | 25.00 |
| `ReadRangeAsDataTable` | L3 domain 0 | 51.47 | 53.93 | 50.80 |
| `ReadRangeAsDataTable` | L3 domain 1 | 51.22 | 53.72 | 51.43 |
| `ReadRangeStream` | L3 domain 0 | 25.61 | 25.84 | 25.20 |
| `ReadRangeStream` | L3 domain 1 | 24.83 | 24.00 | 24.66 |

Explicit parallel reads no longer bypass the specialized XML and UTF-8
readers. The dense range, DataTable, and stream modes are effectively equal at
this size, while the typed-object automatic and parallel routes retain the
direct typed reader and materially outperform the forced sequential fallback.
`Parallel` remains an execution preference rather than a promise to discard a
faster single-pass reader; diagnostics report the strategy actually selected.

The public forward-only mapping benchmarks keep parser and projection behavior
separate. `ExcelPublicParallelReadBenchmarks` measures cheap automatic property
mapping, where scheduling may cost more than it saves. The
`ExcelPublicParallelProjectionBenchmarks` crossover lane reads through the same
native XLSX, XLSB, or XLS reader in both methods and performs the same validated,
CPU-heavy row projection; only sequential versus ordered-parallel projection
changes. Both lanes enable bounded schema inference, and the CPU-heavy lane
fails setup unless at least two projection workers actually overlap:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*ExcelPublicParallelReadBenchmarks*" --affinityMasks "0xFFFF,0xFFFF0000" --priority High --invocationCount 1 --unrollFactor 1 --warmupCount 5 --iterationCount 10 --launchCount 1 --outliers DontRemove
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*ExcelPublicParallelProjectionBenchmarks*" --affinityMasks "0xFFFF,0xFFFF0000" --priority High --invocationCount 1 --unrollFactor 1 --warmupCount 5 --iterationCount 10 --launchCount 1 --outliers DontRemove
```

Parsing and decompression stay single-owner in both lanes. The parallel API is
for independent projection work; these benchmarks must not be cited as evidence
that the underlying workbook parser runs concurrently.

### Dated ordered-parallel crossover snapshot (2026-08-09)

The commands above were run on .NET 10 with workstation GC, `High` process
priority, retained outliers, five warmups, ten fixed-work iterations, and each
16-logical-processor L3 domain measured as a separate job. The cheap automatic
mapping lane did not establish a general parallel win: XLSX shared rank 1 on
both domains, XLSB ranged from a 4% lower parallel mean to an unstable 83%
higher mean, and XLS ranged from an unresolved noisy result to a 10% lower
parallel mean. Parallel mapping allocated 11% more for XLSX and 18% more for
XLS/XLSB. Keep cheap mappings sequential unless a representative benchmark
shows otherwise.

With 4,096 deterministic mixing rounds in each row projection, ordered-parallel
mapping produced the following means. Setup verified complete output and failed
unless at least two projection workers overlapped.

| Format | L3 domain 0 sequential / parallel | L3 domain 1 sequential / parallel | Parallel allocation cost |
| --- | ---: | ---: | ---: |
| XLSX | 806.11 / 605.86 ms | 794.71 / 568.93 ms | 1.04-1.05x |
| XLSB | 278.05 / 66.49 ms | 277.80 / 89.79 ms | 7.30-7.33x |
| XLS | 278.27 / 50.26 ms | 270.38 / 49.38 ms | 8.15-8.28x |

This is a crossover result, not a claim that ordinary row mapping is CPU-heavy.
The XLSX reader's decompression and XML work dominates more of the total time,
so its 25-28% reduction is smaller than the 68-82% reductions for XLSB and XLS.
The binary formats also make the snapshot and scheduling allocation tradeoff
especially visible. Select parallel mapping for sufficiently expensive,
independent projection work and measure the real consumer workload.

### Dated DataTable execution-mode write snapshot (2026-08-09)

`ExcelDataTableExecutionBenchmarks` creates and saves the same 25,000-row XLSX
package through the public `InsertDataTable` API in Automatic, Sequential, and
Parallel mode. Setup reopens each package and compares every header and cell
before timing. The timed work includes workbook creation, insertion, and save.

This .NET 10 run used BenchmarkDotNet 0.15.8, workstation GC, the Windows High
performance power plan, fixed `High` process priority, and separate jobs for
both 16-logical-processor L3 domains on the AMD Ryzen 9 9950X3D2. Outliers were
retained.

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*ExcelDataTableExecutionBenchmarks*" --affinityMasks "0xFFFF,0xFFFF0000" --priority High --invocationCount 8 --unrollFactor 1 --warmupCount 12 --iterationCount 20 --launchCount 1 --outliers DontRemove

dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-datatable-execution-paired 40 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj --no-build -- --compare-datatable-execution-paired 40 0xFFFF0000 High
```

| Mode | L3 domain 0 mean (99.9% CI) | L3 domain 1 mean (99.9% CI) | Managed allocation |
| --- | ---: | ---: | ---: |
| Automatic | 27.67 ms (25.48-29.86) | 29.02 ms (27.63-30.41) | 11.22 MB |
| Sequential | 29.75 ms (28.38-31.13) | 29.40 ms (27.49-31.32) | 11.22 MB |
| Parallel | 31.45 ms (29.68-33.23) | 26.48 ms (24.17-28.80) | 11.22 MB |

All three modes shared rank 1 in both BenchmarkDotNet jobs. Automatic and
Sequential use the same direct writer here, while the small changes in their
relative means across CPU domains are useful evidence of the machine's temporal
and domain sensitivity rather than a reason to declare a winner from one
favorable job.

The companion runner therefore measures Automatic and Parallel as alternating
ABBA pairs in one pinned process. On domain 0 their medians were 35.639 ms and
35.640 ms; the paired Parallel/Automatic ratio median was 1.0209 (P25 0.9146,
P75 1.1168). On domain 1 their medians were 32.709 ms and 34.738 ms; the paired
ratio median was 1.0352 (P25 0.9541, P75 1.1217). The interquartile ranges
straddle 1 on both domains. That supports practical parity on this workload,
but it is not a statistical-equivalence proof.

Before this fast path, the same Parallel workload took 1,201.16 ms on domain 0
and 946.88 ms on domain 1 while allocating 432.93 MB. The final path is about
31-36 times faster and uses about 36.6 times less managed memory. A Parallel
request now keeps the specialized package writer, eagerly snapshots values so
later source mutations cannot leak into the workbook, and checks cancellation
during snapshot creation. Package serialization itself remains a specialized
single-pass operation rather than parallel work.

### Dated compact DataReader write snapshot (2026-08-09)

This BenchmarkDotNet 0.15.8 run wrote the same prepared 25,000-row,
eight-column `DataTableReader` to a forward-only XLSX package through each
library's public compact writer. Target-specific setup reopens that target's
package and compares every header and cell without priming the other writers in
the same benchmark process. OfficeIMO 3.2.0 was compared with
SpreadCheetah 1.28.0, Sylvan.Data.Excel 0.5.7, and LargeXlsx 2.0.1 on .NET 10
with workstation GC and the Windows High performance power plan.

The two 16-logical-processor L3 domains on the AMD Ryzen 9 9950X3D2 were
measured as separate jobs. Twelve warmups let tiered compilation settle, and
all methods used the same twelve invocations per sample, twenty measured
iterations, and one launch. Every benchmark process also used the same `High`
priority class to reduce interference from unrelated services; affinity and
priority are both recorded in the BenchmarkDotNet evidence.

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*ExcelDataReaderWriteBenchmarks*" --affinityMasks "0xFFFF,0xFFFF0000" --priority High --invocationCount 12 --unrollFactor 1 --warmupCount 12 --iterationCount 20 --launchCount 1 --outliers DontRemove

dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-datareader-write-paired 40 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj --no-build -- --compare-datareader-write-paired 40 0xFFFF0000 High
```

| Library | L3 domain 0 mean (99.9% CI) | L3 domain 1 mean (99.9% CI) | Managed allocation |
| --- | ---: | ---: | ---: |
| OfficeIMO.Excel | 13.30 ms (12.71-13.90) | 13.71 ms (13.27-14.15) | 6.18 MB |
| SpreadCheetah | 14.36 ms (13.73-14.98) | 14.83 ms (14.48-15.18) | 5.62 MB |
| Sylvan.Data.Excel | 22.45 ms (20.26-24.63) | 20.98 ms (20.45-21.51) | 7.52 MB |
| LargeXlsx | 19.62 ms (18.89-20.35) | 18.95 ms (17.86-20.05) | 5.67 MB |

OfficeIMO recorded the lowest mean on both domains. Its interval overlaps
SpreadCheetah's narrowly on domain 0 and is wholly below it on domain 1;
OfficeIMO's intervals are wholly below Sylvan's and LargeXlsx's on both domains.
The companion ABBA run measured OfficeIMO at 16.911 ms versus 18.092 ms on
domain 0 (ratio of medians 0.9347, paired median 0.9496, P25-P75
0.8738-0.9813) and 15.418 ms versus 15.946 ms on domain 1 (ratio 0.9669,
paired median 0.9639, P25-P75 0.9395-1.0289). Under the repository's 5%
threshold this is a domain-0 win and a domain-1 tie, not a universal fastest
claim. SpreadCheetah retains the managed-allocation lead, although OfficeIMO's
pooled package writer reduced this workload from 6.50 MB to 6.18 MB and also
serves typed, asynchronous, and parallel worksheet exports.

### Dated PowerShell PSObject write snapshot (2026-08-09)

This comparison writes 25,000 mixed ten-column rows to an in-memory XLSX
package. OfficeIMO receives PSObject-like rows through the normal
`InsertObjects` API, including property projection, type inference, and package
serialization. LargeXlsx receives equivalent pre-created dictionary rows
through its streaming API. This is therefore a representative PowerShell export
comparison, not an identical input-contract microbenchmark. Setup validates each
package before timing.

The .NET 10 runner used workstation GC, 12 warmups, 60 measured iterations,
rotated execution order, `High` process priority, and separate runs on both
16-logical-processor L3 domains of the AMD Ryzen 9 9950X3D2. Allocation uses
`GC.GetTotalAllocatedBytes(precise: true)`, so worker-thread allocations from
parallel projection are included.

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare .\Ignore\Benchmarks\psobject-domain0.json --rows 25000 --scenario write-powershell-psobject-mixed-direct --library OfficeIMO.Excel --library LargeXlsx --warmup 12 --iterations 60 --affinity 0xFFFF --priority High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj --no-build -- compare .\Ignore\Benchmarks\psobject-domain1.json --rows 25000 --scenario write-powershell-psobject-mixed-direct --library OfficeIMO.Excel --library LargeXlsx --warmup 12 --iterations 60 --affinity 0xFFFF0000 --priority High
```

| Library | Domain 0 average / median | Domain 1 average / median | Average managed allocation |
| --- | ---: | ---: | ---: |
| OfficeIMO.Excel | 27.07 / 26.74 ms | 22.33 / 19.86 ms | 12.91 MB |
| LargeXlsx | 39.23 / 39.91 ms | 32.91 / 30.58 ms | 10.53 MB |

OfficeIMO was faster by both average and median on both domains for this user
job. LargeXlsx allocated about 2.4 MB less per export, so OfficeIMO does not
claim the allocation lead. The prior OfficeIMO path measured approximately
52-53 ms median on the same machine; direct bounded MemoryStream output,
compact worksheet cells, and ordered parallel PSObject projection account for
the improvement while preserving valid XLSX output and source-row order.

## Engine lanes on .NET Framework and .NET

`--compare-engine-lanes` measures the workbook shapes PSWriteOffice produces, so Windows
PowerShell 5.1 gaps show up at the engine level. The project also builds for `net472` on
Windows; that target compiles only these lanes, with EPPlus and ClosedXML.

- `table-save`: a styled table from 10 mixed-type columns typed as `object`, as PowerShell
  objects arrive (`New-OfficeExcel` with `Add-OfficeExcelTable`).
- `autofit`: the same table with fitted column widths.
- `autofit-writer`: the same rows through `ExcelDocument.CreateWriter` with `AutoFit`, as
  `Export-OfficeExcel` writes them. The competitors run their `autofit` code.
- `table-chart`: the table with a clustered column chart over two adjacent columns. ClosedXML
  does not create charts.
- `table-pivot`: the table with a pivot of average Score and summed TicketCount by Region and
  Department, each measure with a number format.
- `report`: the `report-workbook` sheet without its chart: the frozen table, a cell-value rule,
  a data bar, a color scale and an icon set, a list validation, number formats on two columns
  and the pivot. The pivot lanes compare with EPPlus.

Each lane first checks the saved package: every row, a table part, a fitted width for every
column in the fitting lanes, a chart part in the chart lane, a pivot cache in the pivot lanes
and the four rules and the validation in the report lane.

```powershell
dotnet run -c Release -f net10.0 --project Sources/OfficeIMO.Excel.Benchmarks -- --compare-engine-lanes --rows 5000,10000,25000
dotnet run -c Release -f net472 --project Sources/OfficeIMO.Excel.Benchmarks -- --compare-engine-lanes --rows 5000,10000,25000
```

`--lane` selects lanes by name, and `--iterations` and `--warmups` set the median sample.

### Dated engine-lane snapshot (2026-11-14)

Median ms of 7 runs after 2 warmups, 64-bit processes pinned to one CCD of a shared AMD
Ryzen 9 9950X3D2 workstation; other builds ran at the same time, so read ratios, not absolutes.

| Lane | Rows | .NET 10 OfficeIMO | EPPlus | ClosedXML | .NET Framework OfficeIMO | EPPlus | ClosedXML |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| table-save | 10000 | 13.7 | 298.4 | 363.0 | 54.1 | 257.4 | 466.2 |
| autofit | 10000 | 17.9 | 385.6 | 640.3 | 64.5 | 650.5 | 1038.6 |
| autofit-writer | 10000 | 67.6 | 317.7 | 581.6 | 170.6 | 661.5 | 902.3 |
| table-chart | 10000 | 127.6 | 222.1 | n/a | 258.2 | 261.5 | n/a |
| table-save | 25000 | 31.8 | 611.1 | 672.9 | 106.3 | 572.2 | 1047.6 |
| autofit | 25000 | 35.9 | 621.1 | 1412.0 | 127.0 | 889.7 | 2361.4 |
| autofit-writer | 25000 | 140.6 | 634.3 | 1510.1 | 319.0 | 948.5 | 2307.6 |
| table-chart | 25000 | 513.5 | 537.3 | n/a | 584.2 | 622.8 | n/a |

The pivot lanes, measured the same way later that day (EPPlus only):

| Lane | Rows | .NET 10 OfficeIMO | EPPlus | .NET Framework OfficeIMO | EPPlus |
| --- | ---: | ---: | ---: | ---: | ---: |
| table-pivot | 5000 | 9.0 | 514.6 | 33.9 | 158.8 |
| report | 5000 | 12.4 | 218.8 | 28.4 | 136.5 |
| table-pivot | 10000 | 18.1 | 439.0 | 58.4 | 329.1 |
| report | 10000 | 31.0 | 470.1 | 61.0 | 347.2 |

## Library comparison

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare --rows 2500
```

Each scenario runs only libraries with a directly comparable public API. Legacy
EPPlus runs in a separate process. NPOI comparisons are available through the
opt-in [NPOI runner](../OfficeIMO.Excel.Benchmarks.NPOI/README.md).

Write scenarios keep different capability contracts in separate lanes. The
`write-insertobjects-flat-dictionaries-direct` lane measures editable worksheet
imports, while `write-flat-dictionaries-direct-package` measures forward-only
package writers starting from the same prepared dictionaries. The
`append-plain-rows` lane measures coordinate-cell APIs and therefore excludes
row-only streaming libraries. Input projection is prepared before the timed
delegate unless projection is part of the named contract. Every implementation
must pass an untimed Open XML and semantic-cell equivalence preflight before
its measurements are accepted.

`ExcelExecutionMode.Parallel` permits parallel compute; it does not require
worker fan-out when a specialized single-pass path is faster. In particular,
the rectangular `CellValues` package path snapshots values sequentially. A
focused experiment on the 25,000-row four-column workload made the parallel
snapshot slower, so the benchmark retains the faster production behavior.

### Dated 25K compact DataReader package snapshot (2026-08-10)

This lane writes the same prepared 25,000-row, eight-column `DbDataReader` to a
new XLSX package through each library's forward-only typed-row API. OfficeIMO
used the 3.5.3 `ExcelDocument.WriteDataReader` with shared strings and explicit cell
references disabled. The untimed preflight validates the complete semantic
cell grid before any timings are accepted.

The .NET 10 runner used High process priority, twelve warmups, 31 retained
measurements, and three independent processes on each of two logical CPUs from
separate L3 domains. Execution order was rotated within each process, and
differences below 5% were classified as ties.

| CPU | OfficeIMO medians | SpreadCheetah medians | Sylvan medians | LargeXlsx medians | OfficeIMO outcomes (9 comparisons) |
| --- | ---: | ---: | ---: | ---: | --- |
| CPU 0 (`0x1`) | 21.85, 19.16, 20.57 ms | 21.10, 20.97, 19.82 ms | 27.71, 29.41, 26.37 ms | 23.33, 24.29, 23.13 ms | 7 wins, 2 ties |
| CPU 16 (`0x10000`) | 14.41, 15.30, 14.99 ms | 15.40, 15.39, 15.45 ms | 20.15, 21.44, 20.71 ms | 17.68, 18.72, 17.82 ms | 7 wins, 2 ties |

OfficeIMO was fastest or within the 5% tie margin in every launch-library
comparison: six wins against Sylvan, six against LargeXlsx, and two wins plus
four ties against SpreadCheetah. It also produced the smallest package at
907,354 bytes, compared with 934,903 for LargeXlsx, 978,999 for SpreadCheetah,
and 997,938 for Sylvan. SpreadCheetah and LargeXlsx retained the managed
allocation lead at approximately 5.62-5.67 MiB per export; OfficeIMO's median
was 6.18 MiB and Sylvan's was 7.52 MiB.

Use the measured compact contract for a plain SQL-style export:

```csharp
using (var writer = ExcelDocument.CreateWriter(output,
    new ExcelWriterOptions { IncludeCellReferences = false }, leaveOpen: true)) {
    writer.WriteTable("Data", reader);
}
```

The measured 3.5.3 default writer kept shared strings and explicit references.
It is a different fidelity contract, and options such as table creation or
auto-fit also require richer processing. Reproduce one launch per CPU below;
repeat each command in three independent processes for the table above.

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare .\Ignore\Benchmarks\datareader-compact-cpu0.json --rows 25000 --scenario write-datareader-compact-package --library OfficeIMO.Excel --library Sylvan.Data.Excel --library SpreadCheetah --library LargeXlsx --warmup 12 --iterations 31 --affinity 0x1 --priority High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj --no-build -- compare .\Ignore\Benchmarks\datareader-compact-cpu16.json --rows 25000 --scenario write-datareader-compact-package --library OfficeIMO.Excel --library Sylvan.Data.Excel --library SpreadCheetah --library LargeXlsx --warmup 12 --iterations 31 --affinity 0x10000 --priority High
```

The measured binaries were
`OfficeIMO.Excel.Benchmarks.dll` SHA-256
`482816511FB81853B65B1C6A39767F81849ECFF132A2D597D921A5E6249CEEC4` and
`OfficeIMO.Excel.dll` SHA-256
`AD593FF46DFCB175635422C4B74AD42C7660D167F225F543F08BFA06234CA856`.

### Dated 25K CellValues rectangle snapshot (2026-08-10)

This lane writes the same 25,000-row, eight-column sales rectangle and validates
the complete semantic cell grid before accepting either implementation. OfficeIMO
receives prepared coordinate/value tuples through the editable `CellValues` API
and takes its required defensive snapshot. LargeXlsx receives the corresponding
typed rows through its forward-only writer with cell references disabled. This
is an equivalent-output product comparison, not an identical-input
microbenchmark.

The .NET 10 runner used High process priority, twelve warmups, 31 retained
measurements, and three independent processes for each 16-logical-processor L3
domain. OfficeIMO's large contiguous rectangle path writes inline strings and
standards-valid implicit data-cell coordinates; small rectangles retain explicit
references and the existing shared-string policy. Differences below 5% are
classified as ties.

| CPU domain | OfficeIMO medians | LargeXlsx medians | Launch outcomes |
| --- | ---: | ---: | --- |
| Domain 0 (`0xFFFF`) | 15.18, 13.39, 12.24 ms | 15.16, 14.09, 11.91 ms | 1 OfficeIMO win, 2 ties |
| Domain 1 (`0xFFFF0000`) | 10.91, 13.43, 13.78 ms | 11.14, 14.95, 15.00 ms | 2 OfficeIMO wins, 1 tie |

The mean-time classification produced four OfficeIMO wins and two ties across
the same launches; no launch favored LargeXlsx by 5% or more. OfficeIMO produced
a 907,405-byte package versus LargeXlsx's 934,903-byte package. LargeXlsx kept
the allocation advantage at 3,072.0 KB versus OfficeIMO's 5,543.0 KB because
the editable `CellValues` contract snapshots caller-owned values while the
LargeXlsx comparison streams typed rows. Reproduce one launch per domain with:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare .\Ignore\Benchmarks\cellvalues-domain0.json --rows 25000 --scenario write-cellvalues-rectangle-direct --library OfficeIMO.Excel --library LargeXlsx --warmup 12 --iterations 31 --affinity 0xFFFF --priority High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj --no-build -- compare .\Ignore\Benchmarks\cellvalues-domain1.json --rows 25000 --scenario write-cellvalues-rectangle-direct --library OfficeIMO.Excel --library LargeXlsx --warmup 12 --iterations 31 --affinity 0xFFFF0000 --priority High
```

### Dated 25K dictionary-stream snapshot (2026-08-10)

The forward-only dictionary lane was run in three independent processes per
CPU domain on .NET 10, using twelve warmups, 31 retained measurements, High
process priority, and the same 25,000 prepared dictionaries for both writers.
Differences below 5% are classified as ties.

| CPU domain | OfficeIMO medians | LargeXlsx medians | Launch outcomes |
| --- | ---: | ---: | --- |
| CPU 0 (`0x1`) | 24.60, 23.04, 23.26 ms | 24.68, 24.80, 25.17 ms | 2 OfficeIMO wins, 1 tie |
| CPU 16 (`0x10000`) | 20.12, 20.11, 19.78 ms | 22.19, 21.27, 22.07 ms | 3 OfficeIMO wins |

OfficeIMO allocated 7,149.1 KB per invocation and LargeXlsx allocated
6,031.6 KB. The timing evidence therefore favors OfficeIMO in five launches
and ties one, while LargeXlsx retains the allocation advantage. Reproduce one
launch per domain with:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare .\Ignore\Benchmarks\dictionary-stream-cpu0.json --rows 25000 --scenario write-flat-dictionaries-direct-package --library OfficeIMO.Excel --library LargeXlsx --warmup 12 --iterations 31 --affinity 0x1 --priority High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj --no-build -- compare .\Ignore\Benchmarks\dictionary-stream-cpu16.json --rows 25000 --scenario write-flat-dictionaries-direct-package --library OfficeIMO.Excel --library LargeXlsx --warmup 12 --iterations 31 --affinity 0x10000 --priority High
```

The hash-pinned Mark Pflug 65K-record read comparisons are available as focused
BenchmarkDotNet classes:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*MarkPflug65KXlsxBenchmarks*"
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*MarkPflug65KXlsBenchmarks*"
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*MarkPflug65KXlsbBenchmarks*"
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*XlsbOfficeIMOPipelineBenchmarks*"
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --profile-markpflug65k-xls-officeimo 100
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --profile-markpflug65k-xls-sylvan 100
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --profile-markpflug65k-xlsb-officeimo 100
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --profile-markpflug65k-xlsb-sylvan 100
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-markpflug65k-xls-paired 40 0x1 High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-markpflug65k-xlsb-paired 40 0x1 High
```

For one fixed-work run across both measured CPU domains, add affinity jobs and
use the same invocation count for every method and job:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*MarkPflug65KXlsxBenchmarks*" --affinityMasks "0x1,0x10000" --priority High --invocationCount 1 --unrollFactor 1 --warmupCount 5 --iterationCount 15 --launchCount 1 --outliers DontRemove
```

These suites compare library methods within each CPU job, so method baselines
and absolute per-job results are the appropriate shape. Do not combine those
method baselines with an `--apples` job-baseline comparison.

### Dated 65K XLSX snapshot (2026-08-10)

The fixed-work command above was run locally on .NET 10 with workstation GC,
High process priority, the Windows High performance power plan, and an AMD
Ryzen 9 9950X3D2. CPU 0 and CPU 16 are the first logical processor in each
measured L3 domain. Every method read the same hash-pinned workbook and passed
the row, cell, and payload observation before measurement.

| Library | CPU 0 mean (median) | CPU 16 mean (median) | Managed allocation |
| --- | ---: | ---: | ---: |
| OfficeIMO.Excel | 248.4 ms (240.4 ms) | 176.1 ms (185.0 ms) | 366.95-368.04 KB |
| Sylvan.Data.Excel | 473.6 ms (435.6 ms) | 556.4 ms (701.7 ms) | 650.28 KB |
| ExcelDataReader | 844.8 ms (706.6 ms) | 714.8 ms (543.9 ms) | 207,509.89-207,509.97 KB |
| ClosedXML | 1,502.9 ms (1,475.2 ms) | 1,233.5 ms (1,212.0 ms) | 725,534.91-725,536.56 KB |
| EPPlus | 1,379.2 ms (1,132.7 ms) | 862.8 ms (836.4 ms) | 864,345.25-864,434.83 KB |
| MiniExcel | 747.5 ms (602.2 ms) | 623.1 ms (483.6 ms) | 666,370.91-666,372.80 KB |

OfficeIMO has the lowest observed mean and median within both affinity jobs. It
also has the lowest managed allocation by a wide margin. Sylvan,
ExcelDataReader, EPPlus, and MiniExcel changed performance phase during their
isolated processes. Sylvan's broad 99.9% confidence intervals overlap
OfficeIMO on both domains; the run therefore establishes the observed timing
and allocation lead, not a universal statistical separation from every
reader. Outliers were retained, and the full distributions matter more than
selecting one favorable cluster.

The measured assemblies were SHA-256
`1EE9FA523E390F5610352798720D633CB1DA23C4D4DCCDBE7F15777874992CA0`
for `OfficeIMO.Excel.Benchmarks.dll` and
`3D7C721A2DFF57B1505C453A256594C027E13D88F9EB4C6DD2810F75603D89D7`
for `OfficeIMO.Excel.dll`.

### Dated ExcelReader.NET 2.3.0 snapshot (2026-08-31)

This candidate was also compared with ExcelReader.NET 2.3.0 on .NET 10 using
High process priority, workstation GC, the Windows High performance power plan,
and both complete 16-logical-processor cache domains of the same AMD Ryzen 9
9950X3D2 (`0xFFFF` and `0xFFFF0000`). The paired runners use symmetric ABBA
ordering, retain every sample, validate the complete typed read observation, and
validate the generated artifact outside the timed write operation.

For the equivalent 25,000-row XLSX write, OfficeIMO had the lower median on both
domains:

| Cache domain | OfficeIMO median | ExcelReader.NET median | OfficeIMO / ExcelReader.NET |
| --- | ---: | ---: | ---: |
| `0xFFFF` | 4.676 ms | 7.447 ms | 0.6279 |
| `0xFFFF0000` | 4.482 ms | 7.341 ms | 0.6105 |

The native binary write probes deliberately keep non-equivalent competitor
output visible instead of dropping it. ExcelReader.NET's XLS round-tripped its
own values but contained none of the required BIFF8 `DBCell` blocks; its XLSB
round-tripped its own values but omitted the required `BrtWsDim` record. The
runner records those semantic and structural observations and artifact sizes,
but withholds paired timings and ratios until both implementations perform
equivalent work. A future conforming competitor release automatically enters
the timed lane. OfficeIMO setup fails unless every expected BIFF8
`Index`/`DBCell` block is present, so an OfficeIMO regression cannot make this
lane look faster by silently weakening the artifact.

The final equivalent 65K XLSX read rerun, with prefetch disabled, found a tie on
`0xFFFF` and an OfficeIMO win on `0xFFFF0000` under the repository's 5%
threshold:

| Cache domain | OfficeIMO median | ExcelReader.NET median | Ratio of medians | Paired ratio median (P25-P75) |
| --- | ---: | ---: | ---: | ---: |
| `0xFFFF` | 74.932 ms | 75.181 ms | 0.9967 | 0.9920 (0.9596-1.0362) |
| `0xFFFF0000` | 70.980 ms | 75.707 ms | 0.9376 | 0.9448 (0.9085-0.9958) |

The final XLSB matrix puts OfficeIMO ahead of ExcelReader.NET by 12-15% and in
the top rank with Sylvan on both domains. The final indexed XLS paired runs put
OfficeIMO 3-5% ahead of both ExcelReader.NET and Sylvan. Enabling the
experimental bounded XLSX worksheet prefetch made this fixture 19% slower on
both domains. Prefetch therefore remains opt-in and disabled by default; the
negative result is retained instead of being presented as a win.

The Arrow lane uses the same hash-pinned 65K XLSX and explicit schemas that
produce identical field names, Arrow types, nullability, row and cell counts,
and payload and schema checksums. It measures OfficeIMO's generic
`DbDataReader` adapter against `ExcelReader.Arrow` 2.3.0. Forty symmetric ABBA
samples after twelve warmups produced a practical tie with each implementation
recording the lower raw median on one domain:

| Cache domain | OfficeIMO median | ExcelReader.NET median | Ratio of medians | Paired ratio median (P25-P75) |
| --- | ---: | ---: | ---: | ---: |
| `0xFFFF` | 110.011 ms | 113.615 ms | 0.9683 | 0.9622 (0.9203-1.0083) |
| `0xFFFF0000` | 86.557 ms | 86.311 ms | 1.0029 | 1.0036 (0.9591-1.0338) |

The result is top-rank parity, not a universal separation. OfficeIMO's explicit
`ColumnTypes` path avoids source schema sampling, and its 8,192-row
bounded-output lane is validated against the same one-batch payload.
`ExcelReader.Arrow` materializes the complete sheet as one `RecordBatch`.

The warmed BenchmarkDotNet lane used two invocations, ten warmups, and twenty
retained-outlier iterations. OfficeIMO allocated 30.74 MB per conversion versus
31.92 MB for ExcelReader.NET. Its means were 106.56 versus 103.46 ms on
`0xFFFF`, with overlapping 99.9% intervals, and 84.68 versus 86.36 ms on
`0xFFFF0000`. The bounded worksheet-part pool removes the former cold 64-MiB
bucket penalty from steady-state measurements, while the lock-free immutable
UTF-8 shared-string cache removes per-hit monitor contention without weakening
concurrent eviction correctness.

The inferred-schema payloads are also equal, but the schemas are not:
OfficeIMO chooses nullable timestamp/double fields while ExcelReader.NET chooses
required date32/int64 fields for the date and whole-number columns in this
fixture. The runner therefore fails closed before timing instead of publishing
a ratio for non-equivalent work.

The final XLS rerun below used SHA-256
`0D55C592DD8A6BEF096B312FCDF4B5737AE07BD010C69A42246CB18C8C926C4F`
for `OfficeIMO.Excel.Benchmarks.dll` and
`0139562CE332F91F715299FA314559320FA72A0BE3B861DAA37417EE8E0912A3`
for `OfficeIMO.Excel.dll`.

The final XLSX, XLSB, and Arrow measurements used SHA-256
`4572E9B88A01CE8E3D02123C8C78EB15A6095D9A22710F76743EA919C3D252F2`
for `OfficeIMO.Excel.Benchmarks.dll`,
`0BC345371F395BD7B941E06F861CDC77C4D410AEC75BE93A7A9AF856D1A37385`
for `OfficeIMO.Excel.dll`, and
`73CE0854B4F94F755DACB92D397F6FB2FDC0901C661F330B36F83FEF2540AC69`
for `OfficeIMO.Data.Arrow.dll`.

The earlier read/write measurements above used SHA-256
`A76991AE9336A4CFB8A9D6A20F6825C7A6E68896F41FB637C6CEA7F1BE4745F3`
for `OfficeIMO.Excel.Benchmarks.dll` and
`AF8FFC2832A9F19A974D38A26660975B859C5BD513487A2C27DC5A5421CA5374`
for `OfficeIMO.Excel.dll`.

Reproduce the paired lanes on each cache-domain mask with:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-xlsx-paired 40 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-xlsx-paired 40 0xFFFF High prefetch
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-xlsb-paired 40 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-xls-paired 40 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-arrow-paired explicit 40 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-write-paired Xlsx 25000 30 0xFFFF High 8
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-write-paired Xlsb 25000 30 0xFFFF High 8
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-excelreader-write-paired Xls 25000 30 0xFFFF High 8
```

Repeat with `0xFFFF0000` for the second cache domain. A one-logical-processor
mask is not equivalent to either domain-constrained parallel measurement.

Run the allocation lane with:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*ExcelArrowConversionBenchmarks.OfficeIMO_ExplicitSchema" "*ExcelArrowConversionBenchmarks.ExcelReaderNet_ExplicitSchema" --affinityMasks "0xFFFF,0xFFFF0000" --priority High --invocationCount 2 --unrollFactor 1 --warmupCount 10 --iterationCount 20 --launchCount 1 --outliers DontRemove
```

### Dated 65K XLS and XLSB snapshot (2026-08-31)

The legacy-format runner uses twelve warmups followed by eighty symmetric ABBA
samples at High process priority. Each sample averages two reads per library,
alternates which library runs outside the pair, and rejects any row, cell, or
payload observation mismatch. These results used the same workstation and CPU
domains as the XLSX snapshot above.

| Format | Cache domain | OfficeIMO median | Peer median | Ratio of medians | Paired ratio median (P25-P75) |
| --- | --- | ---: | ---: | ---: | ---: |
| XLS vs ExcelReader.NET | `0xFFFF` | 26.737 ms | 27.574 ms | 0.9696 | 0.9806 (0.9360-1.0148) |
| XLS vs ExcelReader.NET | `0xFFFF0000` | 23.414 ms | 25.095 ms | 0.9330 | 0.9206 (0.9000-0.9567) |
| XLS vs Sylvan | `0xFFFF` | 26.115 ms | 27.433 ms | 0.9519 | 0.9658 (0.9200-1.0053) |
| XLS vs Sylvan | `0xFFFF0000` | 23.222 ms | 24.532 ms | 0.9466 | 0.9423 (0.9193-0.9670) |
| XLSB vs Sylvan | `0xFFFF` | 31.001 ms | 31.081 ms | 0.9974 | 1.0068 (0.9915-1.0152) |
| XLSB vs Sylvan | `0xFFFF0000` | 30.710 ms | 31.269 ms | 0.9821 | 0.9855 (0.9762-1.0315) |

The indexed BIFF8 path leads every paired XLS row. Its raw medians are 3-7%
below ExcelReader.NET and 5% below Sylvan after rounding. Under the strict 5%
classification, both domain-0 rows are ties and both domain-1 rows are
OfficeIMO wins. Indexed discovery rejects incomplete, noncontiguous, and
cross-sheet `DBCell` coverage before using the shortcut, while the hot reader
still verifies every decoded cell's row identity. XLSB is a domain-sensitive
tie with Sylvan: each library has one lower raw median and both paired
distributions remain close to parity. The isolated four-library XLSB matrix
also ranks OfficeIMO first on both domains. It reports 31.96/29.98 ms for
OfficeIMO, 36.21/35.36 ms for ExcelReader.NET, 31.98/28.62 ms for Sylvan, and
122.37/116.72 ms for ExcelDataReader. OfficeIMO allocates about 116 KB per read,
versus 344 KB for Sylvan and 73.8 MB for ExcelDataReader.

The timed observer folds every typed value into the deterministic checksum one
word at a time. This preserves row, cell, type, order, and payload validation
without making byte-at-a-time checksum bookkeeping the dominant workload. A
separate BenchmarkDotNet process for every library keeps allocation and
isolated timing visible, while the ABBA runner controls short-run ordering drift.
Both views are retained because this processor's two cache domains can favor
different implementations.

Reproduce both timing domains and the allocation run with:

```powershell
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-markpflug65k-xls-paired 80 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-markpflug65k-xls-paired 80 0xFFFF0000 High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-markpflug65k-xlsb-paired 80 0xFFFF High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --compare-markpflug65k-xlsb-paired 80 0xFFFF0000 High
dotnet run -c Release -f net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- --filter "*MarkPflug65KXlsbBenchmarks.OfficeIMO" "*MarkPflug65KXlsbBenchmarks.ExcelReaderNet" "*MarkPflug65KXlsbBenchmarks.Sylvan" "*MarkPflug65KXlsbBenchmarks.ExcelDataReader" --affinityMasks "0xFFFF,0xFFFF0000" --priority High --invocationCount 4 --unrollFactor 1 --warmupCount 10 --iterationCount 20 --launchCount 1 --outliers DontRemove
```

The four `--profile-markpflug65k-*` commands are lightweight profiling loops,
not publication-grade benchmark runs. The fixture is authenticated during
setup, and every measured library invocation must produce the expected row
count, cell count, and deterministic payload observation. The paired commands
control short-run ordering drift; use the BenchmarkDotNet class filters above
when statistical error and allocation measurements are required.

The XLS lane includes OfficeIMO, ExcelReader.NET, Sylvan.Data.Excel, and
ExcelDataReader. The XLSX lane includes those readers plus ClosedXML and
MiniExcel, and EPPlus when you accept its licence with
`-AcceptLibraryLicense epplus`. The XLSB lane includes the four compatible readers: OfficeIMO,
ExcelReader.NET, Sylvan.Data.Excel, and ExcelDataReader. Every implementation
reads the same fourteen typed columns and must produce the same row count, cell
count, and deterministic payload observation before a measurement is accepted.
Write-focused libraries such as LargeXlsx and SpreadCheetah remain in the write
suites and are not applicable to these read lanes. Every library is a peer in
the matrix; no implementation is framed as an opponent or universal baseline.
The OfficeIMO-only XLSB pipeline diagnostic is not part of that library matrix;
it isolates public multi-sheet dispatch from the underlying worksheet reader
when profiling a demonstrated OfficeIMO bottleneck.

The suite keeps materially different contracts in separate lanes. Compact
writers omit explicit cell references for forward-only throughput, while the
normal OfficeIMO writer preserves the editable worksheet model. Shared-string
reads distinguish forward-only scans from rectangular materialization, and
DataTable reads distinguish automatic type inference from a caller-prepared
typed schema. These lanes should not be collapsed into one ranking.

The `write-datareader-table` lane requires a real worksheet table and
AutoFilter in addition to equivalent cell values. The AutoFit variant also
requires custom column widths. A library that only styles the cell range is
excluded from these lanes instead of being credited with the cheaper contract.

String-storage readers are compared on separately validated shared-string and
inline-string fixtures. In a 25,000-row Windows run with twenty warmups and nine
measurements, OfficeIMO's forward reader measured 15.98 ms for shared strings
and 20.71 ms for inline strings; Sylvan.Data.Excel measured 20.46 ms and 25.50
ms respectively. These are workstation measurements rather than universal
constants, so rerun the focused scenarios before making a release claim.

For release-style evidence:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- comparison-suite --out-dir .\artifacts\benchmarks\comparison-current --row-set 2500,25000 --warmup 20 --iterations 9
```

The twenty warmups let tiered compilation settle before the custom rotated
runner starts measuring; fifteen warmups still produced visibly bimodal
isolated read results on ARM64.
The suite writes JSON, CSV, Markdown, and a manifest. Its results are local
engineering evidence; the published-results block below comes only from the
cataloged comparisons measured with `Build/Run-LibraryComparisonBenchmarks.ps1`.
Refresh that block from the catalog with:

```powershell
.\Build\Benchmarks\Update-BenchmarkReadmes.ps1
```

Focus the package-copy workbook merge scenario:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare --rows 25000 --scenario copy-worksheet-package --warmup 1 --iterations 3
```

Compare row scanning, selective field access, full `GetValues`, and typed getters:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare .\Ignore\Benchmarks\excel-datareader-25000.json --rows 25000 --scenario read-datareader-readonly,read-datareader-first-column,read-datareader-getvalues,read-datareader-typed --warmup 3 --iterations 15
```

Compare the fastest package-native write paths:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare .\Ignore\Benchmarks\excel-write-25000.json --rows 25000 --scenario write-datareader-compact-package,write-typed-rows-compact-package --warmup 20 --iterations 31
```

## Published comparison results

This block shows the published runs of the Excel library comparisons for the
platform and framework named in each entry, from the
[benchmark evidence catalog](../../Website/static/data/benchmarks/evidence/index.json).
The [Excel benchmark page](https://officeimo.com/benchmarks/excel/) shows every
platform and framework. A comparison without a published run says so instead of
showing numbers.

<!-- officeimo-excel-benchmark-table:start -->
#### XLS 65K typed reading

Windows · net10.0 · Standard run · 2026-11-19 · AMD Ryzen 9 9950X3D2 (32 threads) · Windows 11 (10.0.26300.9974) · .NET 10.0.15

Workload: Case=Default

| Case | OfficeIMO | Sylvan.Data.Excel | ExcelReader.NET | OneDocument.Spreadsheets | ExcelDataReader |
| --- | ---: | ---: | ---: | ---: | ---: |
| XLS 65K typed reading | **26.3 ms** | 29.2 ms (1.11×) | 31.3 ms (1.19×) | 39.0 ms (1.48×) | 130 ms (5.0×) |

- **OfficeIMO and Sylvan.Data.Excel are about as fast** (similar allocations · 1 case)
- **OfficeIMO is 1.19× faster than ExcelReader.NET** (OfficeIMO allocates 7.7× more · 1 case)
- **OfficeIMO is 1.48× faster than OneDocument.Spreadsheets** (OfficeIMO allocates 10× less · 1 case)
- **OfficeIMO is 5.0× faster than ExcelDataReader** (OfficeIMO allocates 503× less · 1 case)
- Times are medians; results whose confidence intervals overlap are reported as even.
- Runner: BenchmarkDotNet · median · 5 warmups · 15 iterations · 1 launch · sequential

#### XLSB 65K typed reading

Windows · net10.0 · Standard run · 2026-11-19 · AMD Ryzen 9 9950X3D2 (32 threads) · Windows 11 (10.0.26300.9974) · .NET 10.0.15

| Case | OfficeIMO | ExcelReader.NET | Sylvan.Data.Excel | Excel-PRIME | OneDocument.Spreadsheets | ExcelDataReader |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Default | **30.4 ms** | 32.1 ms (1.06×) | 35.3 ms (1.16×) | 98.5 ms (3.2×) | 54.9 ms (1.81×) | 151 ms (5.0×) |
| Prefetch | — | **22.6 ms** | — | — | — | — |
| SinglePass | **19.4 ms** | — | — | — | — | — |
| TypedStyles | — | — | — | **106 ms** | — | — |

- **OfficeIMO and ExcelReader.NET are about as fast** (OfficeIMO allocates 8.1× more · 1 case)
- **OfficeIMO is 1.16× faster than Sylvan.Data.Excel** (OfficeIMO allocates 2.6× less · 1 case)
- **OfficeIMO is 3.2× faster than Excel-PRIME** (OfficeIMO allocates 589× less · 1 case)
- **OfficeIMO is 1.81× faster than OneDocument.Spreadsheets** (OfficeIMO allocates 5.5× less · 1 case)
- **OfficeIMO is 5.0× faster than ExcelDataReader** (OfficeIMO allocates 556× less · 1 case)
- Times are medians; results whose confidence intervals overlap are reported as even.
- Runner: BenchmarkDotNet · median · 5 warmups · 15 iterations · 1 launch · sequential

#### XLSX 65K typed reading

Windows · net10.0 · Standard run · 2026-11-19 · AMD Ryzen 9 9950X3D2 (32 threads) · Windows 11 (10.0.26300.9974) · .NET 10.0.15

| Case | OfficeIMO | ExcelReader.NET | Excel-PRIME | OneDocument.Spreadsheets | Sylvan.Data.Excel | HypeLab.IO.Excel | XLibur | ExcelDataReader | MiniExcel | ClosedXML |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Default | **40.6 ms** | 56.5 ms (1.39×) | 347 ms (8.6×) | 182 ms (4.5×) | 209 ms (5.2×) | 388 ms (9.6×) | 415 ms (10×) | 562 ms (14×) | 662 ms (16×) | 1.82 s (45×) |
| DefaultNumbers | **46.6 ms** | — | — | — | — | — | — | — | — | — |
| DefaultNumbers_Prefetch | **46.4 ms** | — | — | — | — | — | — | — | — | — |
| InternStrings | — | **64.7 ms** | — | — | — | — | — | — | — | — |
| Loaded | **77.2 ms** | — | — | — | — | — | — | — | — | — |
| Memory | **37.0 ms** | 53.6 ms (1.45×) | — | — | — | — | — | — | — | — |
| Prefetch | **38.4 ms** | 40.8 ms (1.06×) | — | — | — | — | — | — | — | — |
| SinglePass | **26.5 ms** | — | — | — | — | — | — | — | — | — |
| TypedStyles | — | — | **343 ms** | — | — | — | — | — | — | — |

- **OfficeIMO is 1.29× faster than ExcelReader.NET** (OfficeIMO allocates 8.1× more · geometric mean of 3 cases)
- **OfficeIMO is 8.6× faster than Excel-PRIME** (OfficeIMO allocates 249× less · 1 case)
- **OfficeIMO is 4.5× faster than OneDocument.Spreadsheets** (OfficeIMO allocates 6.7× less · 1 case)
- **OfficeIMO is 5.2× faster than Sylvan.Data.Excel** (OfficeIMO allocates 6.4× less · 1 case)
- **OfficeIMO is 9.6× faster than HypeLab.IO.Excel** (OfficeIMO allocates 845× less · 1 case)
- **OfficeIMO is 10× faster than XLibur** (OfficeIMO allocates 995× less · 1 case)
- **OfficeIMO is 14× faster than ExcelDataReader** (OfficeIMO allocates 1895× less · 1 case)
- **OfficeIMO is 16× faster than MiniExcel** (OfficeIMO allocates 8655× less · 1 case)
- **OfficeIMO is 45× faster than ClosedXML** (OfficeIMO allocates 7196× less · 1 case)
- Times are medians; results whose confidence intervals overlap are reported as even.
- Runner: BenchmarkDotNet · median · 5 warmups · 15 iterations · 1 launch · sequential

#### XLSX data-reader writing

Windows · net10.0 · Standard run · 2026-11-19 · AMD Ryzen 9 9950X3D2 (32 threads) · Windows 11 (10.0.26300.9974) · .NET 10.0.15

Workload: RowCount=25000 · Case=Default

| Case | OfficeIMO | SpreadCheetah | LargeXlsx | Sylvan.Data.Excel | OneDocument.Spreadsheets |
| --- | ---: | ---: | ---: | ---: | ---: |
| XLSX data-reader writing | **16.9 ms** | 20.1 ms (1.18×) | 23.9 ms (1.41×) | 28.6 ms (1.69×) | 33.9 ms (2.0×) |

- **OfficeIMO is 1.18× faster than SpreadCheetah** (OfficeIMO allocates 1.15× more · 1 case)
- **OfficeIMO is 1.41× faster than LargeXlsx** (OfficeIMO allocates 1.14× more · 1 case)
- **OfficeIMO is 1.69× faster than Sylvan.Data.Excel** (OfficeIMO allocates 1.17× less · 1 case)
- **OfficeIMO is 2.0× faster than OneDocument.Spreadsheets** (OfficeIMO allocates 1.39× less · 1 case)
- Times are medians; results whose confidence intervals overlap are reported as even.
- Runner: BenchmarkDotNet · median · 5 warmups · 15 iterations · 1 launch · sequential
<!-- officeimo-excel-benchmark-table:end -->

EPPlus 8 is licensed under PolyForm Noncommercial unless you buy a commercial
licence, so it is a restricted library in
[`Build/benchmark-libraries.json`](../../Build/benchmark-libraries.json). Its cases
run only when `OFFICEIMO_BENCHMARK_ENABLED_LIBRARIES` lists `epplus` (the shared
runners set it from `-AcceptLibraryLicense epplus`) and `EPPlusLicense` holds
your own EPPlus licence declaration. Otherwise they are left out of every run.
`--include-legacy-epplus` adds the isolated EPPlus 4.5.3.3 (LGPL) subprocess;
its AutoFit path needs `libgdiplus` on macOS:

```powershell
dotnet run -c Release --framework net10.0 --project .\OfficeIMO.Excel.Benchmarks\OfficeIMO.Excel.Benchmarks.csproj -- compare --rows 25000 --scenario write-bulk-report --include-legacy-epplus --warmup 1 --iterations 3
```
