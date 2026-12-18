---
title: "Access Databases"
description: "Read and create MDB and ACCDB databases, edit rows, queries, forms, reports, macros and VBA, and export reports to PDF, HTML or images from .NET and PowerShell."
order: 54
meta.seo_title: "Read and create Access MDB and ACCDB files in .NET"
verified: 2026-12-13
---

`OfficeIMO.Access` reads, creates and edits Microsoft Access databases through one `AccessDocument` model. It works with Jet 4 MDB and ACE ACCDB files and reads tables from Access 97 (Jet 3) files. You can define tables, queries, forms, reports, macros and VBA modules, preview forms and export report pages. Microsoft Access, DAO, OLE DB and database providers are not required.

OfficeIMO never runs SQL, VBA, macros or events from a database and never opens linked tables.

## Install

```shell
dotnet add package OfficeIMO.Access
dotnet add package OfficeIMO.Workflows   # report PDF, HTML and images, CSV and Excel table export
```

```powershell
Install-Module PSWriteOffice
```

The packages target `netstandard2.0`, `net10.0` and `net472` on Windows.

## Read a native table

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using AccessDocument source = AccessDocument.Load("source.accdb", new AccessLoadOptions {
    AccessMode = OfficeDocumentAccessMode.ReadOnly,
    TableNames = new[] { "Contacts" },
    MaxInputBytes = 64L * 1024 * 1024,
    MaxRows = 1_000_000
});

Console.WriteLine($"{source.Profile}: {source.CatalogStatus}");
AccessTable contacts = source.Tables["Contacts"];
foreach (AccessColumn column in contacts.Columns)
    Console.WriteLine($"{column.Name}: {column.DataType}");

using AccessDataReader reader = contacts.OpenDataReader();
int name = reader.GetOrdinal("DisplayName");
while (reader.Read())
    Console.WriteLine(reader.IsDBNull(name) ? "(null)" : reader.GetString(name));
```

The same calls read MDB and ACCDB files. `AccessDataReader` is a `DbDataReader`, so it also works with `DataTable.Load`. Field order and types come from the native schema. Binary and long values stream from native storage through `GetStream`; attachments and multivalued fields are exposed as `AccessComplexValue` with bounded, checksum-validated decoding.

`TableNames` limits user-schema decoding; required system metadata is still read. Load options also bound input bytes, pages, catalog objects, metadata bytes, value bytes, rows traversed and chain depth. Keep the document open while readers, streams or attachments are in use.

## Inspect queries, links and application objects

```csharp
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("application.accdb");

foreach (AccessQueryDefinition query in database.Queries)
    Console.WriteLine(query.HasSql ? query.Sql : $"{query.Name}: {query.NativeRecords.Count} native records");

foreach (AccessTable table in database.Tables.Where(t => t.IsLinked))
    Console.WriteLine($"{table.Name} -> {table.LinkedTable!.ForeignTableName}");

foreach (AccessDesigner form in database.Forms)
    Console.WriteLine($"{form.Name}: {form.Definition?.RecordSource}");

foreach (AccessVbaModuleInfo module in database.VbaProject.Modules)
    Console.WriteLine(module.Source ?? module.SourceLimitation);
```

Saved queries are inert records. SQL text is reconstructed for qualified simple single-table `SELECT` and two-part `UNION` shapes; other definitions report `HasSql = false` and keep their exact native records. Linked-table connection strings are shown with credential fields redacted, and linked targets are never opened.

## Edit VBA

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("application.accdb");
OfficeVbaProject project = database.GetVbaProject();
project.SetModuleSource("BusinessLogic",
    "Option Explicit\r\nPublic Function IsReady() As Boolean\r\n IsReady = True\r\nEnd Function\r\n");
project.AddModule("Utilities", "Public Const RetryCount As Long = 3\r\n");
database.SetVbaProject(project);
database.Save("edited.accdb");
```

`GetVbaProject` returns a detached model; changes reach the database only through `SetVbaProject` and `Save`. Standard and class modules support replacement, addition, removal and rename, and existing form or report code-behind can be replaced. VBA editing is qualified for unprotected Jet 4 and ACE 12/14 application storage. Signed projects cannot be authored, and the save does not compact the database.

## Create a database

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Create(new AccessCreateOptions {
    Format = AccessFileFormat.Accdb,
    DatabaseTitle = "Contacts"
});
AccessTable contacts = database.Tables.Add("Contacts");
contacts.Columns.AddAutoNumber("Id");
contacts.Columns.Add("Name", AccessDataType.ShortText, maxLength: 120);
contacts.Indexes.AddPrimaryKey("PK_Contacts", "Id");
contacts.AppendRow(new AccessRowValues { ["Name"] = "Ada" });

database.Save("contacts.accdb");
```

```powershell
$database = New-OfficeAccess -Title Contacts
try {
    $contacts = $database | Add-OfficeAccessTable -Name Contacts -PassThru
    $contacts | Add-OfficeAccessColumn -Name Id -Type AutoNumber -PrimaryKey
    $contacts | Add-OfficeAccessColumn -Name Name -MaxLength 120
    @{ Name = 'Ada' }, @{ Name = 'Grace' } | Add-OfficeAccessRow -Table $contacts
    $database | Save-OfficeAccess -Path ./contacts.accdb
} finally {
    $database | Close-OfficeAccess
}
```

Use `AccessFileFormat.Mdb` or an `.mdb` path for Jet 4 output. Saving checks primary and unique keys and enforced relationships. `SaveAsync`, `ToBytes` and stream overloads write the same file.

## Edit rows

Rows are selected by an ascending Int32 or AutoNumber primary key. Related tables can change together in one `BeginUpdate` scope, which checks the final keys and relationships when you commit.

```csharp
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("contacts.accdb");
database.Tables["Contacts"].EditRows(new[] {
    AccessRowEdit.Insert(2, new AccessRowValues { ["Name"] = "Grace" }),
    AccessRowEdit.Update(1, new AccessRowValues { ["Name"] = "Ada Lovelace" })
});
database.Save();
```

```powershell
Open-OfficeAccess -Path ./contacts.accdb {
    $contacts = Get-OfficeAccessTable Contacts
    $contacts | Set-OfficeAccessRow -Key 1 -InputObject @{ Name = 'Ada Lovelace' }
    Add-OfficeAccessRow -Table $contacts -Key 3 -InputObject @{ Name = 'Edsger' }
}
```

The PowerShell block saves and closes the database when it completes. Use `-ReadOnly` to read without allowing changes.

```powershell
$database = Open-OfficeAccess -Path ./contacts.accdb -ReadOnly
try { $database | Get-OfficeAccessRow -Table Contacts | Format-Table }
finally { $database | Close-OfficeAccess }
```

To load a CSV file into a table with typed columns, follow the [CSV import example](/showcase/access-csv-import/) in C# or PowerShell.

## Design forms and reports

Add tables first, then forms, reports and macros in the same document. Positions and sizes use `OfficeLength`, so you can work in inches, points or millimeters.

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Create();
AccessTable stock = database.Tables.Add("Stock");
AccessColumn item = stock.Columns.Add("Item", AccessDataType.ShortText, 120);
AccessColumn units = stock.Columns.Add("Units", AccessDataType.Int32);

AccessDesign layout = new AccessDesign("Stock", OfficeLength.Inches(5), OfficeLength.Inches(0.35))
    .TextBox("ItemText", item, AccessBounds.Inches(0.1, 0.05, 2.5, 0.25))
    .TextBox("UnitsText", units, AccessBounds.Inches(3, 0.05, 1, 0.25));

AccessDesigner report = database.Reports.Add("StockReport", layout);
report.EditLayout(design => design
    .ReportSections(OfficeLength.Inches(0.4), OfficeLength.Inches(0.4))
    .Label("Heading", "Stock on hand", AccessBounds.Inches(0.1, 0.05, 2.5, 0.3), AccessSection.ReportHeader)
    .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"),
        AccessBounds.Inches(3, 0.05, 1, 0.3), AccessSection.ReportFooter));

AccessDesigner form = database.Forms.Add("StockForm", layout);
AccessMacro notice = database.Macros.Add("Notice", AccessMacroAction.MessageBox("Stock list", "Inventory"));
form.BindMacro(AccessEventKind.Load, notice);
database.Save("stock.accdb");
```

Edit a saved form or report through the same objects.

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("stock.accdb");
AccessDesigner report = database.Reports["StockReport"];
report.Caption = "Stock by item";
report.Controls["ItemText"].Bounds = AccessBounds.Inches(0.2, 0.05, 2.6, 0.25);
report.Controls["Total"].Expression = AccessExpression.Parse("=Max([Units])");
report.Sections[AccessSection.ReportHeader].Height = OfficeLength.Inches(0.5);
database.Save();
```

Each change checks the stored layout. A layout that OfficeIMO cannot edit safely fails with the reason and stays unchanged. Macros, VBA and event bindings are stored without being run.

## Export a report

Supply the rows for the report. OfficeIMO lays out the pages and writes them as a searchable PDF, one HTML file or images. The example needs `OfficeIMO.Workflows`.

```csharp
using OfficeIMO;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Workflows;

using AccessDocument database = AccessDocument.Load("stock.accdb");
AccessReportPlan plan = database.Reports["StockReport"].PrepareReport();
var rows = new[] {
    new AccessRowValues { ["Item"] = "Ink", ["Units"] = 3 },
    new AccessRowValues { ["Item"] = "Paper", ["Units"] = 12 }
};
AccessReportPage[] pages = plan.Paginate(rows,
    new AccessReportPageSettings(OfficePageSizes.A4, OfficeLength.Inches(0.5))).ToArray();

pages.SaveAsPdf("stock.pdf");
pages.SaveAsHtml("stock.html");
pages.SaveAsImages("stock-pages", new AccessImageExportOptions { Scale = 1.5 });
```

<figure class="imo-docs-result"><a href="/downloads/showcase/workflows/access-equipment-loans/preview.png" data-pf-media><img src="/downloads/showcase/workflows/access-equipment-loans/preview.png" alt="An Access report that lists loaned equipment by category with due dates and the longest loan in each group" width="1123" height="792" loading="lazy" decoding="async" /></a><figcaption>A grouped report exported to PDF. The <a href="/showcase/access-equipment-loans/">equipment loans example</a> has the complete code for the tables, the query and the report.</figcaption></figure>

Use `form.CreateFormPreview(rows)` for a drawing of a form. `AccessPreviewOptions` sets the culture, the clock for date expressions, the font and combo box labels.

## Export a table and compare databases

```csharp
using OfficeIMO.Access;
using OfficeIMO.Workflows;

using AccessDocument before = AccessDocument.Load("contacts.accdb");
before.Tables["Contacts"].SaveAsCsv("contacts.csv");
before.Tables["Contacts"].SaveAsExcel("contacts.xlsx");

using AccessDocument after = AccessDocument.Load("contacts-edited.accdb");
AccessAuditComparison changes = before.CompareTo(after, new AccessCompareOptions { TableName = "Contacts" });
foreach (AccessAuditRowChange row in changes.RowChanges)
    Console.WriteLine($"{row.Key}: {row.Change}");
```

`database.Audit()` lists tables, queries, application objects and the references between them. `table.ExportAttachments(column, directory)` extracts attachment files.

## Convert between MDB and ACCDB

The file extension selects the target. A save refuses to drop content unless you accept it.

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("sales.mdb");
AccessOperationReport assessment = database.AssessSave("sales.accdb");
foreach (OfficeDiagnostic diagnostic in assessment.Diagnostics)
    Console.WriteLine(diagnostic.Message);
assessment.ThrowIfLoss();
database.Save("sales.accdb");
```

## Files from other people

`AccessLoadOptions.UntrustedDefaults` opens a database read-only with lower limits for file size, rows, catalog objects and field sizes.

```csharp
using OfficeIMO.Access;

using AccessDocument database = AccessDocument.Load("incoming.accdb", AccessLoadOptions.UntrustedDefaults);
Console.WriteLine($"{database.Tables.Count} tables, {database.Macros.Count} macros");
```

## Save behavior

Saving an unmodified loaded database copies it byte for byte, including application, compiled, signed and protected content. Path saves replace an existing file in one step. Set `FileConflict = OfficeFileConflictPolicy.Fail` in `AccessSaveOptions` to refuse an existing file, or `Rename` to write a numbered copy.

## Limits

- Row edits need a local table with an ascending Int32 or AutoNumber primary key. Tables with data macros reject row edits.
- Forms and reports support labels, text boxes, buttons, check boxes, combo boxes on forms and embedded bitmaps. Subforms, subreports, charts and ActiveX controls are preserved but not created.
- MDB and ACCDB conversion covers table databases. Queries, forms, reports, macros and VBA block a conversion.
- Protected and encrypted databases are not decrypted; their catalogs remain undecoded with diagnostics.
- Jet 3 (Access 97) files are read-only.
- Calculated fields, unsupported encodings and out-of-range Decimal definitions return `AccessOpaqueValue` with the stored bytes and a reason.

The [support contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md) lists every supported layout.

## Related

- [Access support contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md) with qualified profiles and independent evidence
- [Generated operation matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/CAPABILITIES.md)
- [API reference](/api/access/)
- [OfficeIMO.Access product page](/products/access/)
