# OfficeIMO.Reporting.Crystal

Read Crystal Reports `.rpt` files in .NET without the Crystal runtime, fill them with your own rows or the rows saved in the file, and save them with the OfficeIMO.Reporting output packages.

## What works today

You can inspect a definition even when its formulas, chart layout or data bindings prevent execution. Use `Load` to check execution and save with the strict loss policy to check a particular output. A load alone cannot establish that the pages match the original.

The [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/SUPPORT.md) separates historical corpus results, limits and comparisons with the original producer.

## Install

```sh
dotnet add package OfficeIMO.Reporting.Crystal
dotnet add package OfficeIMO.Reporting.Pdf
```

## The format key

Crystal Reports encrypts most of what a `.rpt` file contains, its definition and its saved rows, with a 16-byte key. Most Crystal files are encrypted, so without the key OfficeIMO can't open them. The key belongs to the file format: it is the same for every report, and it isn't a password you chose. OfficeIMO doesn't include it, doesn't derive it and can't tell you what it is. You supply it as `FormatKey`, and OfficeIMO uses it only to decrypt the file in memory.

Without the key, loading an encrypted report stops with `CRYSTAL_FORMAT_KEY_REQUIRED`, and an inventory lists the file as `CRYSTAL_INVENTORY_PROTECTED_DEFINITION`. Reports that aren't encrypted load without it. Keep the key where you keep other secrets: out of source control, scripts and command history.

## Save a report with its saved data

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Pdf;

byte[] key = File.ReadAllBytes("crystal-format.key"); // the 16 bytes you supply

var report = CrystalReport.Load("Orders.rpt", new CrystalReportLoadOptions { FormatKey = key, UseSavedData = true });
report.SaveAsPdf("Orders.pdf");
```

## Save a report with your own rows

Leave out `UseSavedData` and pass the rows. `CreateDataTable` returns an empty table with the columns the report expects:

```csharp
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Pdf;

byte[] key = File.ReadAllBytes("crystal-format.key");
var live = CrystalReport.Load("Orders.rpt", new CrystalReportLoadOptions { FormatKey = key });
using var orders = live.CreateDataTable(live.DatasetNames[0]);
// Fill the table from your own source.
live.WithData(new ReportData(orders)).SaveAsPdf("Orders.pdf");
```

Loading a report never opens a connection. For a table-backed report, the host can explicitly call [`WithDatabaseAsync`](../OfficeIMO.Reporting/README.md#read-rows-from-an-approved-database) on the unbound report. The host maps aliases and integer join keys and approves each generated query. OfficeIMO never executes stored SQL, procedures or connection instructions from the file. `DefaultPaperSize` fills in a paper size the report leaves to the printer, and `SubstitutePrinterFonts` accepts replacement fonts for printer fonts. `CrystalReportLoadOptions.UntrustedDefaults` lowers the limits for files you don't control.

A saved report can reuse a numeric lower-bound filter when the file contains the matching captured parameter. Its value stays fixed for that snapshot. To change it, load the report without `UseSavedData` and pass fresh rows. A report saved with an empty data catalog also needs application rows.

For the version 14 procedure layout with repeated text groups, supply fresh rows and all five parameters. Bind the timestamp and number under their declared names, including the leading `@`, and set the three text prompts separately. The caller obtains the data. OfficeIMO does not connect to the database or run the procedure.

The version 14 tabular thumbnail profile stores a PNG or a missing value per row. The worksheet preserves the PNG bytes as Base64 text. Use `Convert.FromBase64String` to recover the bytes from a populated cell. This layout supports tabular export only.

## Supply a hierarchy with pictures

For a supported version 14 hierarchy, supply one row per instance. Use unique Int32 IDs and set the parent column to `DBNull.Value` for each root. A parent can appear later in the input. The report visits parents before children and orders siblings by ID. Missing parents and cycles stop execution.

For a database picture in the group header, use `Convert.ToBase64String(bitmapBytes)` in the corresponding string column, or `DBNull.Value` for no image. Page output accepts a BMP with the physical dimensions stored in the template. Page rendering limits each encoded string to 32,767 characters and charges image bytes and pixels against the import limits remaining for that run. Data-only output keeps the original text without decoding pictures. Each export format applies its own text limits. OfficeIMO never resolves a picture field as a file path or URL.

## Supply linked child rows

Set `ReportData.SubreportResolver` for a report that needs linked child data. Use `request.CreateDataTable()` to create the requested schema and `request.Parameters` to select the rows. The returned table is copied. Returning `null` stops the export with `REPORT_SUBREPORT_DATA_MISSING`.

For a page header linked only to report parameters, there is one request per placement. The same snapshot repeats on every page. Both `PageNumber` and `DetailRowIndex` are null. A detail placement receives a separate request for each visible invocation with the zero-based parent row index.

A version 14 detail link can pass an integer parent key to a numeric child parameter. For the supported shared total, the report header resets a shared number to zero. Each child selects matching rows and adds one numeric field per row. The parent footer prints the final value. Return finite, non-null amounts for matching rows. A child with no matches leaves the total unchanged. A document from `WithData` keeps the same child rows for every save.

On-demand subreports stay inactive by default. To include a supported child in static page output, set `CrystalReportLoadOptions.ExpandOnDemandSubreports` before loading the report. A detail can pass values to declared child parameters. A link that also identifies a child field uses the parent key to select matching rows. Supply the child data through the same resolver. A parent-only data export never requests the child. Editable RDL cannot preserve the interactive link and refuses the expansion.

## Print with the report layout

The paginator keeps nested groups together when they fit and repeats the requested group headings on continuation pages. A section in a repeating header can use `InRepeatedGroupHeader` in Crystal or Basic to hide its caption on the first or following pages. A running value in a group header reflects its first row. The footer reflects its last row. Mailing labels keep one record's detail sections in the same slot.

In single-line captions with built-in PDF fonts, a tab moves the following text to its stop. OfficeIMO also preserves the tab in the PDF’s logical text. Other readers can turn it into a space or trim it from the end of the line.

A running label can use a global string in Crystal or Basic syntax. For example, with source rows A, B and C, filtering out B and sorting in reverse gives two different results. A `WhileReadingRecords` formula that appends each label prints ABC and A. A `WhilePrintingRecords` formula in a visible detail section prints C and CA. Each run starts with an empty string. The result must fit the text capacity declared for the formula.

A single-level group header can start a page based on the first row in that group. For example, `Not OnFirstRecord` starts each group after the first on a new page. Crystal and Basic formulas can also check `OnLastRecord`. If the last group has several rows, its first row is still before the last record.

A detail section can calculate its fill in Crystal or Basic. For example, `If RecordNumber Mod 2 = 0 Then Color(32,64,96) Else DefaultAttribute` colors every second record in the selected, sorted output. A page break preserves the count. `crNoColor` removes the fill. `DefaultAttribute` keeps the section's own color.

Visibility and font formulas read the field before formatting. A visibility test such as `CurrentFieldValue < CCur(0.0002)` can distinguish two amounts that both print as zero. For example, `If CurrentFieldValue < 0 Then crRed Else DefaultAttribute` prints negative values in red and keeps the original font color for the rest. A rounded Currency subtotal still compares at its stored precision.

For fields with numeric highlighting, inspect `CrystalReportObject.Highlights` in priority order. Each rule has an inclusive threshold and a text color. A missing background keeps the original fill. The first matching rule sets both colors. Null values keep the base appearance.

Crystal and Basic display formulas can use local variables and loops to format fields, footer sums and cross-tab cells. Basic assigns text to `Formula`. The current value stays numeric in the dataset.

A cross-tab display formula can use the full matrix on every page. For example, `GridValueAt(CurrentRowIndex, GetColumnPathIndexOf(), CurrentSummaryIndex)` reads the row total. A display formula must also use `CurrentFieldValue`. Formatting changes the caption and leaves the numeric sum intact. See the [function index](FORMULAS.md) for the supported groups and labels.

A grouped XI cross-tab can print a Currency sum and average under two row headings and year and quarter columns. With blank surrounding bands, the grid keeps each parent heading with its children on the page. Responsive HTML shows that grid as one table with merged headings and includes the positioned pages for printing. A heading that crosses a page boundary or a value that would need clipping stops strict printing. The report still exposes its rows.

A supported chart uses the declared group summary and the shared chart renderer. Its presentation differs from the native plot. Strict output rejects this difference. Check the [support matrix](../OfficeIMO.Reporting/SUPPORT.md) before choosing an export policy.

## Inspect the definition

`ReadDefinition` and `ReadDefinitionAsync` accept a path or a stream. The reader starts at the current stream position and leaves the stream open. Use `definition.Properties` for the stored title, subject, author, keywords, comments and UTC timestamps. Each group can also identify its caption, order formula and parent field. Check the findings before relying on a missing reference. This example reads an unencrypted report.

```csharp
using OfficeIMO.Reporting.Crystal;

var definition = await CrystalReport.ReadDefinitionAsync(
    "Orders.rpt", CrystalReportLoadOptions.UntrustedDefaults);
foreach (var section in definition.Sections) {
    Console.WriteLine($"{section.Kind} has {section.Objects.Count} objects");
}
foreach (var finding in definition.Findings) {
    Console.WriteLine($"{finding.Code} at {finding.Location}");
}
```

For a cross-tab, inspect `CrossTabLayout` and `CrossTabCells` on the object. Each entry describes an authored heading, label or summary. A null row and column level identifies a heading or label. Level zero denotes a grand total. For example, a summary with row level one and column level zero totals the columns for an outer row group. The entry's `Content` holds the field or text, position, style and formula references.

Check `IsComplete` before treating an empty list as evidence that the file has no such data. A partial definition still includes the declarations and objects the reader could identify. A chart or cross-tab has its own groups and measures. A linked subreport has a separate definition and a list of parameter links. Formulas retain their source, purpose, syntax and declared dependencies.

For a linked detail section, match the subreport to `Sections` by `SectionOrdinal`. Its `Conditions` collection includes the visibility formula. When the report defines the page and the child placement, the child can occupy the entire detail section. You can inspect the links and formula source even when the expression cannot run or the report has no printable page.

For a supported embedded bitmap, `CrystalReportObject.EmbeddedPicture` includes the dimensions in pixels, scale factors and a SHA-256 fingerprint. The object rectangle remains in twips. A recognized picture can still be too large for its page. The reader shares the byte and pixel limits across the report and its children.

An available saved directory gives you `DeclaredSavedRows` and `SavedFields` without reading the row payloads. A missing count means the directory was absent or unreadable. Zero means the report contains an empty directory. Each saved field links its qualified name to a field declaration by index. Search includes these table aliases and names even when the report cannot run.

Set `UseSavedData` to request the main report's stored rows. `CopySavedRecords()` returns an independent copy, or null when no rows were requested or the snapshot was unavailable. Check the findings for missing data. These rows may include records hidden by the report. Treat all report content as untrusted and potentially sensitive.

An encrypted root still requires the caller's format key. An unrecognized query session produces `CRYSTAL_QESESSION_UNSUPPORTED` and leaves the other declarations available. Inspection opens no database connection and executes no report code.

## Evaluate formulas

`ReadDefinition` returns the stored text without executing it. `Load` binds supported Crystal and Basic formulas. Supply the report culture, print instant and data refresh time on `ReportData` when the report uses them. The [function index](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting.Crystal/FORMULAS.md) lists the available forms, differences and missing functions by family.

For example, `If HasValue({?LanguageCode}) Then GetValueDescriptions({?LanguageCode}) Else 'unset'` can display the selected label without reading a missing optional value. Set the parameter to its typed value, such as a number, even when the displayed label is text. A formula can still require a record, a group or the final page count at its placement.

A formula can display the source label, the locale used to select the data or details about the viewer. Set only the values the report may use. A path passed to `Load` stays private unless you also supply it as `FileName`. No account lookup occurs.

```csharp
var data = new ReportData(rows) {
    FileName = "Orders.rpt",
    SelectionLocale = "fr-CA",
    EnterpriseUser = (Id: null, Name: "Sales", TimeZone: "UTC,0")
};
var bound = report.WithData(data);
```

A selection such as `{Orders.Amount} >= {?Minimum} and {Orders.Status} like 'Open*'` runs before grouping. Only rows that evaluate to true are included. A group footer can use `PercentOfSum({Orders.Amount}, {Orders.Region})` when the report declares both sums. The same parameter bindings and selected records feed the table and page outputs.

## Read parameters, formulas and stored rows

`ReadParameters` lists the inputs a report declares, with their types, limits and choices, even when the report itself can't run. Bind by the declared name, not the prompt caption. `RestrictsToChoices` tells you whether a value has to come from `Choices` or the list only suggests values.

`ReadFormulas` returns the source text of the report's formulas. Treat it as untrusted and possibly sensitive.

`ReadSavedRecords` returns **all** rows stored in the main report, including rows its selection or suppression would hide. It runs no formulas and leaves out subreports.

```csharp
using OfficeIMO.Reporting.Crystal;

byte[] key = File.ReadAllBytes("crystal-format.key");
var options = new CrystalReportLoadOptions { FormatKey = key };
foreach (var parameter in CrystalReport.ReadParameters("Orders.rpt", options)) {
    Console.WriteLine($"{parameter.Name} ({parameter.ValueType.Name}), {parameter.Choices.Count} choices");
}

using var rows = CrystalReport.ReadSavedRecords("Orders.rpt", options);
Console.WriteLine(rows.Rows.Count);
```

## Compare two reports or search a folder

Use the same load settings for both files. This comparison checks the properties the reader understands, including subreports and their links. For a line or box, inspect `CrystalReportObject.Drawing` for the endpoint, stroke and corner radius. On a date field, `CrystalReportObject.DateTimeFormat` distinguishes the run culture's short date (`d`) from a fixed month, day and year. `AppendTwelveHourClock` tells you whether a time will follow the date. Inside a text paragraph, `CrystalTextRun.DateTimeFormat` also tells you when a date uses the Gregorian calendar. For a month and year, the comparison includes the printed separator. The comparison omits saved rows and leaves field values and formula text out of the results.

```csharp
using OfficeIMO.Reporting.Crystal;

var limits = CrystalReportLoadOptions.UntrustedDefaults;
var before = CrystalReport.ReadDefinition("Before.rpt", limits);
var after = CrystalReport.ReadDefinition("After.rpt", limits);
foreach (var change in before.Compare(after)) {
    Console.WriteLine($"{change.Kind} {change.Location} {change.Property}");
}

var reports = CrystalReport.Search("Reports", "Orders", recurse: true, options: limits);
foreach (var report in reports) {
    Console.WriteLine($"{report.RelativePath} has {report.References.Count} matches");
    foreach (var blocker in report.Blockers) {
        Console.WriteLine($"{blocker.Key} {string.Join(", ", blocker.Value)}");
    }
}
```

`Unresolved` means at least one definition is incomplete. Matching properties alone cannot establish equality in this case. Change locations use zero-based positions in ordered lists. Moving an item can affect several positions. A page setup change can reflect different printer defaults even if the margins on the rendered page look the same.

Two visibility rules can have the same display name. The reader checks the referenced formula and its result type even if the formula appears later in the file. A missing or mismatched rule leaves the definition incomplete and identifies the reference in the report. Comparison checks which rule each section or object uses. It also checks the evaluation phase of a formula. If a formula displays the record or group selection text, even a change in spacing in that selection can appear in the output.

Choose a local directory you trust. Search returns each RPT file, including those with no matches and those the reader could not open. Omit the name to list all references. Check the scope to distinguish the main report from an embedded report. An alias can differ from the physical table name. If an unbound name has several dots, search keeps the field name and reports a gap because it cannot identify the alias. Treat paths and names as untrusted report content and check blockers before concluding that a name is absent.

On a parameter, `Prompt` gives the stored question. `LookupField` names the field that supplies choices when the report declares one. Search includes the lookup field and leaves the question private. A true `IsCommandParameter` identifies a command or procedure argument from its declaration without opening a connection.

See the [OfficeIMO.Reporting README](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Reporting/README.md) for parameters, options and the other formats.
