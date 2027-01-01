# OfficeIMO.Reader.Excel

Excel workbook ingestion for `OfficeIMO.Reader.Core`. Install this package when a reader needs XLSX, XLSM, XLSB, or XLS support, then compose it explicitly:

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Excel;

OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddExcelHandler()
    .Build();
```

For CSV import and export, install the separate `OfficeIMO.Excel.Csv` adapter.
Keeping conversion outside the Reader package avoids pulling CSV behavior into
applications that only need generic Excel document extraction.

To read Excel 2003 XML SpreadsheetML, register `AddExcelHandler()` and set
`ReaderOptions.DetectionMode` to `ReaderDetectionMode.PreferContent`. The Reader
recognizes the SpreadsheetML `Workbook` namespace and uses the existing
spreadsheet importer. For editable migration, load the file with `ExcelDocument.Load` and save it as `.xlsx`.

## Install

```sh
dotnet add package OfficeIMO.Reader.Excel
```

## Select a worksheet

Set `ReaderExcelOptions.SheetName` to a literal worksheet name, or `SheetNumber`
to its one-based position. Setting both is an error. When both are omitted, Reader
uses `ReadOptions.SheetName` or the zero-based `ReadOptions.SheetIndex`. Without
a selection, Reader reads every worksheet. An explicit `A1Range` or `HasHeaderRow`
overrides the corresponding setting in `ReadOptions` independently. The defaults
are the used range and a header row.

A numeric name such as `"2"` remains a name. Positional selection is resolved
once per workbook and applies to chunks, rich content, assets and inspection
without changing the registered options. A position outside the workbook fails.

A chart sheet is read at its place among the sheets, as a chunk with the title, axis titles, series and categories of
its chart. Name it in `SheetName` to read only that sheet. Reads with an `A1Range` leave chart sheets out.

## Cell text

Extracted cell text is what each cell's number format displays, because that is what a reader of the workbook
sees and what questions about it refer to:

| Stored value | Number format | Extracted text |
| --- | --- | --- |
| `0.032` | `0.0%` | `3.2%` |
| `31200` | `"$"#,##0` | `$31,200` |
| `45306` | `yyyy-mm-dd` | `2024-01-15` |
| `0.5625` | `h:mm AM/PM` | `1:30 PM` |
| `1.25` | `# ?/?` | `1 1/4` |
| `12345.678` | `0.00E+00` | `1.23E+04` |
| `0.30000000000000004` | General | `0.3` |
| `1` (boolean) | | `TRUE` |

The same text appears in chunk text, Markdown tables and `ReaderTable` rows for XLSX, XLSM, XLSB, XLS and
SpreadsheetML input. Formatting uses the invariant culture so a workbook produces the same text on every machine;
workbooks do not record the locale they were edited in. Set `CellTextCulture` to display separators for a
specific culture. Literal currency symbols and locale tags in a format are kept as written. Each style's number
format is resolved once per workbook, not per cell. Text cells, including shared strings, keep their stored text.
A cell without its own style uses its row's custom style, otherwise its column's style, as
`ExcelCell.GetFormattedText()` does. Numbers read as `decimal` through `ReadOptions.NumericAsDecimal` display the same way.

Set `CellText = ReaderExcelCellText.Raw` for stored values instead: invariant numbers, ISO 8601 timestamps for
date-formatted cells and `True`/`False` booleans.

```csharp
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddExcelHandler(new ReaderExcelOptions { CellText = ReaderExcelCellText.Raw })
    .Build();
```

OpenDocument spreadsheets are read by `OfficeIMO.Reader.OpenDocument`, which uses the display text stored in the
file.

## Project an open workbook

With `OfficeIMO.Reader.Excel` imported, call `document.ReadDocument(sourceName,
options, formatOptions, cancellationToken)` on a caller-owned `ExcelDocument`.
It uses the canonical Reader mapping, snapshots both option sets, including
native read options, and enforces the projection's output budgets. `Full` is the
default. The workbook remains open for subsequent `InspectEmbeddedPayloads` reads.

The source name supplies citations without reopening a file or inventing its
byte hash, length or timestamp. Input and package admission settings cannot
retroactively constrain the earlier native load; configure them when loading
the workbook. Lean projection still requires a modern XML source model.

## Text and metadata projection

`ReaderOptions.Projection = ReaderProjection.TextAndMetadata` supports XLSX,
XLSM, XLTX, XLTM and XLAM. It retains table text, saved values, links and requested
formula/comment/visibility evidence while skipping Markdown rendering and image
asset reads before allocation. Formula inspection does not calculate results or
refresh external connections.

Requested package evidence uses bounded inert payload descriptors. Unknown sizes
remain explicit without an unrequested scan. VBA part/signature-relationship
metadata is retained; binary module decoding is marked
`module-payload-unrequested`.

XLSB, binary XLS families and the separate legacy spreadsheet handlers require
`Full`. The lean profile refuses their native binary-to-XML projection, including
mislabeled modern filenames. Ordinary reads keep their existing format support.
Native parser limits remain separate from Reader's aggregate result budgets.

`OpenXmlMaxPartUncompressedBytes` and `OpenXmlMaxTotalUncompressedBytes` apply
native declared part/aggregate expansion admission before model loading, even
when `Inspection` is null. Configured ceilings produce terminal
`OfficeLimitExceededException` with the native failure retained; they are not
retried as password failures. These are package admission bounds, not a hard
limit on process memory or every decoder's actual work.


The standard Excel handler also reads raw BIFF2–4 XLS worksheets and BIFF4 XLW workbooks in the full projection. The result carries the early BIFF import profile and loss warnings. See the [Excel 2–4 worksheet guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.excel-guide.md#recover-excel-24-worksheets) for the supported values and workbook boundaries.

Selected Lotus 1-2-3, Quattro Pro, Multiplan, Works, SYLK (`.slk`), and DIF (`.dif`) spreadsheet sources are included in `OfficeIMO.Excel` but remain opt-in at the Reader registration boundary:

```csharp
OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
    .AddExcelAndLegacyHandlers(new ReaderExcelOptions {
        LegacyImport = new SpreadsheetImportOptions {
            MaxInputBytes = 64 * 1024 * 1024
        }
    })
    .Build();

OfficeDocumentReadResult workbook = reader.ReadDocument("archive.wk1");
```

The combined registration applies the same immutable legacy options to every legacy spreadsheet route. `AddLegacySpreadsheetHandler(...)` remains available when the normal Excel handler is registered separately or is not needed.

Legacy warnings include the detected profile, structured-versus-salvage quality, and feature-level losses. The handler never executes macros or refreshes external links.

SYLK/DIF project stored values through the same Excel table reader. SYLK expressions and formatting are omitted with warnings; DIF error markers remain literal text with warnings. The [Excel profile coverage](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.excel-guide.md#profile-coverage) defines the exact grammar and limits. `SpreadsheetImportOptions.TextEncoding` is snapshotted at registration; when absent, the per-read `ReaderOptions.TextEncoding` applies, then Windows-1252. A Unicode BOM takes precedence. `OfficeIMO.Reader.All` includes these formats when `IncludeLegacySpreadsheet` is enabled, which is the preset default.

Rows are read in blocks of `ReaderExcelOptions.ChunkRows`. When a block's Markdown table would exceed
`ReaderOptions.MaxChars`, it is split between rows into several chunks that each repeat the title and header,
so no row is dropped; a single row longer than `MaxChars` stays whole in its own chunk with a warning.
Each chunk and its row table cite the emitted worksheet interval. The first chunk
includes the selected range's first row when `HasHeaderRow` is enabled.
Repeated header text in later chunks comes from that first row.

Without an `A1Range`, Reader reads the cells that hold a value or a formula. Cells that
only carry a style do not extend a sheet, and more than 100 blank rows or columns in a row
are left out with a warning, so a value far down or far to the right is read without the
blank cells before it.

Table extraction admits at most `ReaderExcelOptions.MaxProjectedCells` cell positions
across the selected sheets and ranges, 5,000,000 by default. Each block of rows takes the
sheet's width without those blank columns. A sheet that needs more than is left is cut to
the rows that fit, with a warning that says how many were read. Smaller sheets after it are
still read whole, and larger ones share what is left. Raise the option for larger workbooks
you trust, or select a smaller `ReaderExcelOptions.A1Range`. When the limit has no room for
a single row below the header of any sheet, the read fails with
`OfficeLimitExceededException` (`excel.MaxProjectedCells`).

The workbook's own tables are listed under their names and may together take as many cell
positions again. The tables of a sheet that was cut are not listed again. They leave out the same long stretches of blank rows, with a warning. A
table that does not fit is named in a warning, and its rows stay in the worksheet's table.

Links come from cell hyperlinks, also on cells without content, and from `HYPERLINK`
formulas. A formula target that is put together from other cells uses their saved values.
When a target is only known after a calculation, a warning says so.

## Incremental path reads

`reader.Enumerate(path, options)` yields the existing Excel row chunks on demand and releases the
workbook when the enumerator is disposed. It opens the OfficeIMO.Excel workbook and metadata but avoids
building the complete Reader rich graph. Use `ReadDocument` for workbook metadata and assets.
Stream input and document processors retain the materialized contract.

Registration snapshots `ReaderExcelOptions.ReadOptions`, its culture and execution thresholds.
Caller-supplied delegates remain caller-owned and must be safe for concurrent use.

Applicable native Excel read ceilings, including shared-string limits during
loaded-model projection, become terminal `OfficeLimitExceededException` values
with the native owner, limit, effective maximum and inner exception preserved.
Lazy enumeration, batch, folder and nested ZIP reads retain that classification.
Input and metadata read limits do not retroactively admit an already-loaded
model. Dense-range and XML data-reader buffering options retain their native API
scope; they are not whole-operation allocation guarantees for streamed extraction.

## Inspect stored formulas, comments and hidden state

```csharp
OfficeDocumentReadResult workbook = reader.ReadDocument("review.xlsx", new ReaderOptions {
    Inspection = new ReaderInspectionOptions()
});
foreach (OfficeDocumentMetadataEntry entry in workbook.Metadata) {
    if (entry.Category == OfficeDocumentInspectionCategories.Formula)
        Console.WriteLine($"{entry.SourceObjectId}: {entry.Value}");
}
```

Formula records distinguish the stored formula declaration, projected expression,
stored value/type and interpreted cached value. `hasStoredValue` distinguishes an
absent cache from an available saved value; inspection never recalculates formulas.
Cell notes and threaded comments retain available author, reply and resolution
identifiers, including comments attached to otherwise empty cells. `SheetName` and
`A1Range` select formula/comment evidence. Visibility records retain authored hidden
sheet, row and column definitions for the selected sheets.

Package and content-safety inspection use the loaded owner and original-package
capture. Payload and VBA records remain inert. Inspection metadata is available on
rich or structured reads; incremental row chunks do not carry a complete inspection
record collection. [Reader Core](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.reader.md#inspect-review-and-saved-content)
defines the shared budgets and terminal resource failures.

## Targets and dependencies

- Targets: `netstandard2.0`, `net10.0` and `net472` on Windows.
- OfficeIMO dependencies: `OfficeIMO.Reader.Core`, `OfficeIMO.Excel`, and `OfficeIMO.Core`.
- License: MIT.
