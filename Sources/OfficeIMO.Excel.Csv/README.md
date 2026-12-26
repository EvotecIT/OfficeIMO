# OfficeIMO.Excel.Csv

`OfficeIMO.Excel.Csv` provides bidirectional CSV and Excel conversion without
coupling either core format package to the other. CSV parsing, schema inference,
compression, and writing remain owned by `OfficeIMO.Csv`; worksheet insertion,
range extraction, and workbook saving remain owned by `OfficeIMO.Excel`.

## Install

```powershell
dotnet add package OfficeIMO.Excel.Csv
```

## Import CSV into Excel

```csharp
using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;

using var workbook = ExcelDocument.Create();
ExcelCsvReport imported = workbook.ImportCsv("sales.csv");
workbook.Save("sales.xlsx");
```

`ImportCsv` takes a path, a `Stream` or a loaded `CsvDocument`; for CSV text, pass
`CsvDocument.Parse(text)`. `ImportCsvAsync` runs a path or stream import on a worker
thread. `CsvExcelExportOptions` sets how CSV goes into a workbook, for imports and for
`ToExcel` and `SaveAsExcel`; its `CsvLoad` takes the `CsvLoadOptions` for parsing and
typed projection. Its defaults enable delimiter detection and schema inference
(`DetectDelimiter = true`, `InferSchema = true`).

```csharp
var options = new CsvExcelExportOptions {
    CsvLoad = new CsvLoadOptions {
        Delimiter = ';',
        InferSchema = true,
        SchemaSampleRows = 1000
    }
};
workbook.ImportCsv("sales.csv", options);
```

The import returns `ExcelCsvReport`, an `OfficeConversionReport` with the imported
row count. Its `DelimiterText` is the delimiter that was actually used, including one
selected by delimiter detection, and `TableName` is the sanitized, unique table name
that was actually created.

## Export Excel data to CSV

```csharp
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;

using var workbook = ExcelDocument.Load("sales.xlsx");
workbook["Sales"].SaveAsCsv("sales.csv");
```

`ToCsv(new ExcelCsvExportOptions { Range = "A1:C20" })` returns a materialized `CsvDocument`. Call its `ToCsv(CsvSaveOptions)` or `ToBytes(CsvSaveOptions)` to serialize it. `ExcelCsvExportOptions` sets how a worksheet is written as CSV. `CsvDocument.ToExcel` returns a detached workbook, and `SaveAsExcel` picks the workbook format from the path extension (XLSX for a stream). For a template, a password or another format, create the workbook, call `ImportCsv` and save it with `ExcelSaveOptions`. `LossPolicy`, `FileConflict` and `MaxOutputBytes` on either options type apply to the file that is written; `CsvSave` sets only the CSV format.

To convert files or streams without opening either document, call `DataConversion.Convert` from OfficeIMO.Data.Conversions with `ExcelDataFormats.Provider` from OfficeIMO.Data.Conversions.Excel in its options; it reads and writes CSV, TSV, XLSX, XLSB and XLS in one call.

`SaveAsCsv` writes to a path or a stream, keeps rows streaming and returns `OfficeConversionReport`. Its options retain CSV compression, encoding, date/culture/null formatting, append and no-clobber behavior. `ToCsvAsync` and `ToExcelAsync` return `OfficeConversionResult<T>`. Conversion reports identify omitted headers, typed schema projection and unassessed workbook fidelity; `LossPolicy = OfficeLossPolicy.Fail` rejects those findings before persistence. The adapter transports rows through `IDataReader`/`DbDataReader`;
it does not contain another CSV parser or Excel engine.

## Targets and dependencies

- Targets: `netstandard2.0`, `net10.0` and `net472` on Windows.
- OfficeIMO dependencies: `OfficeIMO.Csv` and `OfficeIMO.Excel`.
- External dependencies: none beyond those format packages.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 2 | 0 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Excel.Csv` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
