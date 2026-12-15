# OfficeIMO.Data.Conversions.Excel

Worksheets in OfficeIMO structured-data conversions: worksheets and workbooks to JSON, JSON Lines, YAML, TOML and XML, and the rows of JSON, YAML, TOML and XML data to new workbooks or into existing worksheets.

## Install

```powershell
dotnet add package OfficeIMO.Data.Conversions.Excel
```

## Examples

```csharp
using System.Text.Json.Nodes;
using System.Xml.Linq;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Excel;

using ExcelDocument workbook = ExcelDocument.Load("Sales.xlsx");
JsonNode? q3 = workbook["Q3"].ToJson();                                  // an array of row objects
workbook.SaveAsJson("sales.json");                                        // one key per sheet
workbook["Q3"].SaveAsJson("q3.json", new DataConversionOptions { Range = "A1:F200" });

JsonNode.Parse(File.ReadAllText("export.json"))!.SaveAsExcel("export.xlsx");
```

A worksheet is read with first-row headers; path headers such as `address.city` rebuild nested objects. Formulas contribute their cached values. Writing a workbook reports what a cell cannot hold: numbers beyond 15 significant digits become text, date-times lose their offset, and fractional seconds finer than a millisecond are rounded.

`ImportData` writes data rows into an existing worksheet at a position, with the column names as the first row. Text stays literal, so `00127` and `=SUM(A1)` are written as text. The data is read and converted before the sheet changes, so invalid input, or a loss refused with `LossPolicy = OfficeLossPolicy.Fail`, leaves it as it was. Workbook formats are not data inputs. CSV and TSV go through `ImportCsv` from OfficeIMO.Excel.Csv, the one CSV import for worksheets: `CsvReader`, `Culture` and `InferTypes` set the parsing and typing, rows are written as they are read, and loss is reported rather than refused. Call `ImportCsv` directly for its table and placement settings.

```csharp
using ExcelDocument report = ExcelDocument.Load("Report.xlsx");
using FileStream orders = File.OpenRead("orders.json");
OfficeConversionReport imported = report["Orders"].ImportData(orders, DataFormat.Json, startRow: 3, startColumn: 2);

// XML written by ToXml has rows under root/item; Select picks them.
XDocument q3Xml = workbook["Q3"].ToXml(new DataConversionOptions { Range = "A1:F200" });
report["Q3"].ImportData(q3Xml, options: new DataConversionOptions { Select = "root.item" });
report.Save();
```

## Convert files and streams

`ExcelDataFormats.Provider` lets `DataConversion.Convert` read and write XLSX (with XLSM, XLTX, XLTM and XLAM input), XLSB and XLS. CSV and TSV hold one sheet, the first unless `Sheet` names another; JSON, YAML, TOML and XML hold every sheet keyed by name; a workbook with one sheet, or a conversion where `Sheet` names one, gives that sheet's rows without the name key. Between Excel formats the whole workbook is converted; a macro-enabled workbook saved as XLSX loses its VBA project, which the report lists as a loss.

```csharp
var options = new DataConversionOptions { Formats = { ExcelDataFormats.Provider } };
DataConversion.Convert("ledger.xls", "ledger.xlsx", options);
DataConversion.Convert("export.csv", "export.xlsb", options);
DataConversion.Convert("ledger.xlsx", "ledger.json", options);
```

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 10 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Data.Conversions.Excel` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
