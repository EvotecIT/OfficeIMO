# OfficeIMO.Data.Conversions

Streaming conversions between JSON, JSON Lines, YAML, TOML, XML, CSV and TSV. Data flows from each format's own reader to the target's writer as events, so a large file converts with bounded memory. Numbers keep their exact text (`1.10`, 23-digit integers), and everything a target cannot carry is reported in `OfficeConversionReport`.

Worksheets are in [OfficeIMO.Data.Conversions.Excel](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Data.Conversions.Excel/README.md). The `OfficeIMO` package includes both, so `OfficeConverter.Convert("a.yaml", "a.json")` works with one reference.

## Install

```powershell
dotnet add package OfficeIMO.Data.Conversions
```

## Convert documents

```csharp
using System.Text.Json.Nodes;
using System.Xml.Linq;
using OfficeIMO;
using OfficeIMO.Csv;
using OfficeIMO.Data.Conversions;
using OfficeIMO.Toml;
using OfficeIMO.Yaml;

YamlDocument values = YamlDocument.Load("values.yaml");
JsonNode? json = values.ToJson();
OfficeConversionReport report = values.SaveAsJson("values.json");

XDocument.Load("orders.xml").SaveAsJson("orders.json");
JsonNode.Parse(File.ReadAllText("app.json"))!.SaveAsYaml("app.yaml");   // strings YAML 1.1 would retype are quoted
CsvDocument.Load("people.csv").SaveAsJson("people.jsonl");     // JSON Lines from the extension

TomlDocument cargo = TomlDocument.Load("Cargo.toml");
cargo.SaveAsYaml("cargo.yaml");                                // comments travel with their keys
OfficeConversionReport tomlReport = null!;
TomlDocument config = JsonNode.Parse(File.ReadAllText("config.json"))!.ToToml(new() { OnReport = r => tomlReport = r });
TomlDocument.Load("Cargo.lock").SaveAsCsv("packages.tsv", new DataConversionOptions { Select = "package" });  // TSV from the extension

JsonNode response = JsonNode.Parse(File.ReadAllText("response.json"))!;
response.SaveAsCsv("items.csv", new DataConversionOptions { Select = "data.items" });
```

## Convert files and streams

`DataConversion.Convert` converts a stream or a file without opening a document model. Paths take both formats from their extensions; streams name them with `DataFormat`. CSV to TSV and back copies fields as text, so nothing is retyped.

```csharp
using OfficeIMO;
using OfficeIMO.Data.Conversions;

DataConversion.Convert("orders.yaml", "orders.json");
await DataConversion.ConvertAsync("export.csv", "export.tsv");

using FileStream input = File.OpenRead("events.jsonl");
using FileStream output = File.Create("events.yaml");
OfficeConversionReport converted = DataConversion.Convert(input, DataFormat.JsonLines, output, DataFormat.Yaml);
```

Workbooks convert through the same call once their provider is in the options: `ExcelDataFormats.Provider` from OfficeIMO.Data.Conversions.Excel reads and writes XLSX, XLSB and XLS, and `OdsDataFormats.Provider` from OfficeIMO.Excel.OpenDocument reads and writes ODS. Only the packages you reference are loaded.

```csharp
var options = new DataConversionOptions { Sheet = "Q3", Formats = { ExcelDataFormats.Provider } };
DataConversion.Convert("sales.xlsb", "q3.csv", options);
```

JSON files named `.jsonc` (comments and trailing commas) and `.json5` are read too:

```csharp
DataConversion.Convert("settings.json5", "settings.yaml");
```

Their comments are dropped without a finding; to keep `.jsonc` comments in YAML, TOML or XML output, set `CommentHandling = JsonCommentHandling.Allow` in `JsonReader`. The extension only adds to `JsonReader`: its other settings, such as the depth, still apply. A `.json5` file is loaded whole instead of streamed. Neither extension can be an output, and `SaveAsJson` refuses to replace an existing `.jsonc` or `.json5` file, because its comments would be lost.

Files named `.json` and streams stay strict. For a stream, set `JsonReader`, or read JSON5 with `JsonData.Parse(text, JsonSyntax.Json5)`.

Every `To{Target}` method passes its report to `DataConversionOptions.OnReport`. Set `LossPolicy = OfficeLossPolicy.Fail` in `DataConversionOptions` to throw `OfficeConversionException` instead of writing output when anything is lost.

## Read rows as a data reader

`StructuredDataReader` exposes the rows of JSON, JSON Lines, YAML, TOML or XML as a `DbDataReader`, for `SqlBulkCopy`, `OfficeIMO.Data.Arrow`, `DataTable.Load` or `ExcelSheet.InsertDataReader`.

```csharp
using System.Data;
using OfficeIMO.Data.Conversions;

using StructuredDataReader rows = StructuredDataReader.Open("orders.json", new DataConversionOptions { Select = "data.items" });
var table = new DataTable();
table.Load(rows);   // columns such as id, customer.name and lines[0].sku, typed from the data
```

The input is read twice: once to find the columns and their types, then to stream the rows.

## Mapping

- **Rows** come from an array: the root, each document of a YAML stream or JSON Lines file, or the path in `Select`. A root object whose members are all arrays is several tables (`NextResult`, or one sheet each in Excel).
- **Columns** are paths: `address.city`, `tags[0]`. `ArrayColumns = Join` puts scalar arrays in one cell instead. Path headers rebuild nested data on the way back.
- **CSV and TSV types** are inferred per column from canonical spellings only, so `007`, `+1`, `1,000` and `yes` stay text.
- **TSV** uses the `CsvProfile.Tsv` dialect: tab-separated, no quoting, so quotes are data. A value containing a tab or line break fails the conversion unless `CsvWriter` selects `CsvEscapeMode.Backslash`. A `.tsv` or `.tab` path selects TSV for `SaveAsCsv` and `OfficeConverter`.
- **TOML** tables are objects and arrays of tables are arrays; integers, floats and booleans keep their types, and the four date-time kinds stay typed in TOML output and become RFC 3339 text in JSON, YAML and XML. Writing TOML reports what it cannot hold: nulls are omitted, integers beyond 64 bits and floats beyond `double` become strings, a root that is not an object is wrapped in `RootName` (`root`), and values that followed a nested object move ahead of its `[table]` section, because TOML writes a table's values first. Comments directly above a key or header, and after a value, travel to and from YAML and XML; other TOML comments are reported as dropped.
- **XML** follows one convention: the root element is the single top-level key, attributes are `@name`, text beside attributes or elements is `#text`, repeated elements are arrays and `xsi:nil="true"` is null. DTDs are prohibited.
- **YAML** follows the document's schema: YAML 1.1 timestamps and merge keys apply only under `%YAML 1.1` or a forced schema. Aliases are expanded within `MaxAliasExpansion`.

The [structured-data conversions design](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.data-conversions-design.md) lists every mapping rule and loss code.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.Core`, `OfficeIMO.Json`, `OfficeIMO.Yaml`, `OfficeIMO.Toml` and `OfficeIMO.Csv`.
- External dependencies: `System.Text.Json` and `Microsoft.Bcl.AsyncInterfaces` on `netstandard2.0` and .NET Framework 4.7.2.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Convert | 0 | 41 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Data.Conversions` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
