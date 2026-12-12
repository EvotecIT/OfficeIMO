# OfficeIMO.Reporting.Crystal

Native Crystal report input for OfficeIMO reporting.

From your application directory, reference the project in a sibling OfficeIMO checkout.

```sh
dotnet add reference ../OfficeIMO/Sources/OfficeIMO.Reporting.Crystal/OfficeIMO.Reporting.Crystal.csproj
```

Supply a 16-byte key for protected content. OfficeIMO has no built-in format key. Omit the saved-data flag to bind your own rows with `ReportRunOptions.SetData`. Use `definition.CreateDataTable("Records")` for the expected schema. No database is opened.

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;

var definition = CrystalReportImport.Load("orders.rpt", new CrystalReportOptions { FormatKey = callerKey }, useSavedData: true);
var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(new ReportRunOptions()).Run();
```

A saved report can reuse a numeric lower-bound filter when the file contains the matching captured parameter. Its value stays fixed for that snapshot. To change it, load the definition without saved data and pass fresh rows. A report saved with an empty data catalog also needs application rows.

For the version 14 procedure layout with repeated text groups, supply fresh rows and all five parameters. Bind the timestamp and number under their declared names, including the leading `@`, and set the three text prompts separately. The caller obtains the data. OfficeIMO does not connect to the database or run the procedure.

The version 14 tabular thumbnail profile stores a PNG or a missing value per row. The worksheet preserves the PNG bytes as Base64 text. Use `Convert.FromBase64String` to recover the bytes from a populated cell. This layout supports tabular export only.

## Supply a hierarchy with pictures

For a supported version 14 hierarchy, supply one row per instance. Use unique Int32 IDs and set the parent column to `DBNull.Value` for each root. A parent can appear later in the input. The report visits parents before children and orders siblings by ID. Missing parents and cycles stop execution.

For a database picture in the group header, use `Convert.ToBase64String(bitmapBytes)` in the corresponding string column, or `DBNull.Value` for no image. Page output accepts a BMP with the physical dimensions stored in the template. Page rendering limits each encoded string to 32,767 characters and charges image bytes and pixels against the import limits remaining for that run. Data-only output keeps the original text without decoding pictures. Each export format applies its own text limits. OfficeIMO never resolves a picture field as a file path or URL.

## Supply linked child rows

Set `ReportRunOptions.SubreportResolver` before calling `Prepare` for a report that needs linked child data. Use `request.CreateDataTable()` to create the requested schema and `request.Parameters` to select the rows. Preparation snapshots the returned table. Returning `null` reports missing data.

For a page header linked only to report parameters, preparation makes one request per placement. The same snapshot repeats on every page. Both `PageNumber` and `DetailRowIndex` are null. A detail placement receives a separate request for each visible invocation with the zero-based parent row index.

A version 14 detail link can pass an integer parent key to a numeric child parameter. For the supported shared total, the report header resets a shared number to zero. Each child selects matching rows and adds one numeric field per row. The parent footer prints the final value. Return finite, non-null amounts for matching rows. A child with no matches leaves the total unchanged. Reusing the prepared report reuses the same child rows and running values.

An on-demand child stays inactive. For the supported version 14 integer detail link, compile the parent for tabular output to export its selected rows. A request to print the drill-down link returns `CRYSTAL_PRINT_UNSUPPORTED`.

## Inspect parameters, formulas and stored data

`ReadParameters` returns the declared root inputs in order, including their CLR value types and support for optional, multiple or range values. Use the declared name for binding even when a prompt caption differs. Inspection also recognizes compact XI text ranges where the prompt repeats a shortened caption. Check `RestrictsToChoices` before treating suggested values as the only valid inputs. The inventory can inspect a report with unsupported formulas. It does not read saved parameter values or validate the selection logic. An unsupported declaration fails the inventory.

Use `Minimum`, `Maximum` and `MaxLength` for the effective input limits. Call `GetChoices()` for the typed values and display labels in declaration order. When `RestrictsToChoices` is true, bind a listed value. Otherwise the list offers suggestions. Treat values and labels as potentially sensitive.

`ReadFormulas` returns root slots with source and declared dependencies, including unsupported expressions. Treat the text as untrusted and potentially sensitive. A declaration can reference unused fields.

`ExtractSavedRecords` reads the **unfiltered root snapshot**. It can expose data omitted by report selection or suppression. Use it only when access to all stored rows is appropriate. It does not evaluate formulas or include child rows. The result supports data exports only.

```csharp
using OfficeIMO.Reporting.Excel;

var options = new CrystalReportOptions { FormatKey = callerKey };
var parameters = CrystalReportImport.ReadParameters("orders.rpt", options);
foreach (var parameter in parameters) {
    var choices = parameter.GetChoices();
    Console.WriteLine($"{parameter.Name} ({parameter.ValueType.Name}), {choices.Count} choices");
}

var slots = CrystalReportImport.ReadFormulas("orders.rpt", options);
var snapshot = CrystalReportImport.ExtractSavedRecords("orders.rpt", options);
using var rows = snapshot.CopyData("SavedRecords");
snapshot.SaveAsTabularXlsx("stored-rows.xlsx");
```

See the [reporting support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) for input profiles, output limits and producer evidence.
