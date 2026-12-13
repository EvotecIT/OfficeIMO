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
ExcelCsvReport imported = workbook.ImportCsvFile("sales.csv");
workbook.Save("sales.xlsx");
```

Use `ImportCsvText`, `ImportCsv(Stream)`, or `ImportCsv(CsvDocument)` for other
source shapes, and `ImportCsvFileAsync` or `ImportCsvAsync` to run on a worker
thread. One `ExcelCsvOptions` type covers both directions; its `CsvReader` takes the
`CsvReaderOptions` for parsing and typed projection. Its defaults enable delimiter detection and
schema inference (`DetectDelimiter = true`, `InferSchema = true`).

```csharp
var options = new ExcelCsvOptions {
    CsvReader = new CsvReaderOptions {
        Delimiter = ';',
        InferSchema = true,
        SchemaSampleRows = 1000
    }
};
workbook.ImportCsvFile("sales.csv", options);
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

`ToCsv(new ExcelCsvOptions { Range = "A1:C20" }, out report)` returns a materialized `CsvDocument`. Call its `ToString(CsvSaveOptions)` or `ToBytes(CsvSaveOptions)` to serialize it. `CsvDocument.ToExcel` returns a detached workbook; `ExcelCreate` and `ExcelSave` on the same options set how it is created and saved.

To convert files or streams without opening either document, call `DataConversion.Convert` from OfficeIMO.Data.Conversions with `ExcelDataFormats.Provider` from OfficeIMO.Data.Conversions.Excel in its options; it reads and writes CSV, TSV, XLSX, XLSB and XLS in one call.

`SaveAsCsv` keeps rows streaming and returns `OfficeConversionReport`. Its options retain CSV compression, encoding, date/culture/null formatting, append and no-clobber behavior. `ToCsvAsync` and `ToExcelAsync` return `OfficeConversionResult<T>`. Conversion reports identify omitted headers, typed schema projection and unassessed workbook fidelity; `LossPolicy = OfficeLossPolicy.Fail` rejects those findings before persistence. The adapter transports rows through `IDataReader`/`DbDataReader`;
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
