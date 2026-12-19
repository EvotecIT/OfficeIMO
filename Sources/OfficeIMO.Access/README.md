# OfficeIMO.Access

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Access)](https://www.nuget.org/packages/OfficeIMO.Access)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Access?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Access)

Use `AccessDocument` to read Jet 3 and Jet 4 `.mdb` files and ACE `.accdb` files without Microsoft Access or a database provider. Create Jet 4 and ACE 12 databases from scratch, define saved queries, design forms and reports, and convert supported table databases between MDB and ACCDB. File operations never execute SQL, VBA or macros or connect to linked tables.

## Install

```sh
dotnet add package OfficeIMO.Access
```

## Quick start

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="QuickStart" -->
```csharp
using OfficeIMO;
using OfficeIMO.Access;
using OfficeIMO.Drawing;

using AccessDocument database = AccessDocument.Create(new AccessCreateOptions {
    Format = AccessFileFormat.Accdb,
    DatabaseTitle = "Contacts"
});
AccessTable contacts = database.Tables.Add("Contacts");
contacts.Columns.AddAutoNumber("Id", seed: 101);
contacts.Columns.Add("Name", AccessDataType.ShortText, maxLength: 120);
contacts.Indexes.AddPrimaryKey("PK_Contacts", "Id");

using (AccessUpdateScope edit = database.BeginUpdate()) {
    contacts.AppendRow(new AccessRowValues { ["Name"] = "Ada" });
    edit.Commit();
}
database.AssessSave("Contacts.accdb").ThrowIfLoss();
database.Save("Contacts.accdb");
```
<!-- /powerforge:code -->

`AssessSave` checks the requested save against the current operation contract and reports known target-format losses before writing. When changing generation within the same file family, check the [application diagnostics](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#mdb-and-accdb-feature-assessment) for table events, embedded macros and shared resources. `LossPolicy = OfficeLossPolicy.Report` does not authorize removal of these objects.

## What it does

- **Read tables** with schemas, properties, indexes, relationships and forward-only rows, including binary and structured fields.
- **Inspect** saved queries, linked tables, forms, reports, macros and modules without running them.
- **Audit and compare** catalogs, observed dependencies, application objects and selected keyed rows. Export attachment bytes with a source manifest.
- **Edit related tables** offline, add fields, set field rules, manage indexes and save the changes to the original database or a copy.
- **Edit VBA** projects in qualified Jet 4 and ACE databases.
- **Build applications** with typed queries, bound controls, report sections and inert event bindings.
- **Preview forms and reports** using data you supply. Export report pages through `OfficeIMO.Workflows`.
- **Preserve** an unchanged database when you save it again.
- **Strict loss policy** by default: operations report and refuse what they can't carry.

The [Access guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.access-guide.md) shows each of these with examples.

## Save a parameter query

Bind the projection and filter to columns in a new database. `WhereEqual` and action queries infer parameter types from Boolean, Byte, Int16, Int32, Currency, Single, Double, DateTime, ShortText and Guid fields. An AutoNumber filter takes an Int32 parameter. Each call to `WhereEqual` or `OrderBy` returns a new definition, so you can reuse the projection. Saving leaves the query inert. For example, `new AccessSelect(price, recorded).OrderBy(recorded).ThenBy(price)` orders by a Date/Time column and breaks ties by Currency. The same columns can serve as report grouping and detail keys. Supply the ordered rows when evaluating the report.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="ParameterQuery" -->
```csharp
using var database = AccessDocument.Create();
var customers = database.Tables.Add("Customers");
var id = customers.Columns.Add("CustomerId", AccessDataType.Int32);
var name = customers.Columns.Add("LastName", AccessDataType.ShortText);
customers.AppendRow(new AccessRowValues { ["CustomerId"] = 1, ["LastName"] = "Lee" });
var projection = new AccessSelect(id, name);
database.Queries.Add("ById", projection.WhereEqual(id, "MatchId").OrderBy(name));
database.Save("Customers.accdb");
```
<!-- /powerforge:code -->

Use `AccessSelect.All(table)` for a native `SELECT *` that follows the local table schema. In the example above, insert `database.Queries.Add("CustomerListAll", AccessSelect.All(customers).OrderBy(id))` before `Save` to include columns added before saving. To keep the output fixed, pass explicit columns to `new AccessSelect(...)`. A UNION can mix wildcard and explicit branches. For example, `new AccessUnion(AccessSelect.All(current), AccessSelect.All(archive), all: true)` retains duplicates. The tables must still have matching scalar types in the same positions when saved.

While the database is still a new model, use `database.Queries["ById"].Replace(projection.OrderBy(id))` to change the query and its parameters. Call `Rename("CustomerList")` on the same query or `database.Queries.Remove("ById")` to discard the original. A `BeginUpdate()` scope rolls back all three operations if disposed without committing. For a local Jet 4 or ACE 12 database containing only tables, relationships and supported local queries, use fields from the reopened document to replace a query.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="EditQueries" -->
```csharp
using var loaded = AccessDocument.Load("Customers.accdb");
var fields = loaded.Tables["Customers"].Columns;
loaded.Queries["ById"].Replace(new AccessSelect(fields["LastName"], fields["CustomerId"])
    .WhereEqual(fields["CustomerId"], "MatchId")
    .OrderBy(fields["LastName"], descending: true));
loaded.Queries["ById"].Rename("CustomerLookup");
loaded.Queries.Add("ChangeName", AccessAction.UpdateWhereEqual(
    fields["CustomerId"], "MatchId", fields["LastName"], "NewName"));
loaded.Save("Updated.accdb");
```
<!-- /powerforge:code -->

In a supported Access 16 database that has no VBA project yet, you can replace existing local queries with definitions of the same kind. When building an application in one `BeginUpdate()` scope, replace the queries before adding forms, reports, macros or modules. Call `Commit()` after defining the application, then save the document. Adding, renaming and removing queries require a different [catalog layout](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md).

The example stores the UPDATE definition without changing customer records. Loaded files also accept `AccessAction.DeleteWhereEqual` and `AccessCrosstab`. Use `Replace` with the same query kind. For a supported DAO parameter SELECT, `Rename` keeps the stored SQL and parameter spelling. `Replace` writes the new projection and its parameter names. Other saved queries retain their native records. When Access stores extra metadata on the UPDATE filter, keep the source table unchanged. You can replace the match field, assigned field and both parameters. See the [supported query layouts](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md).

Use `loaded.Queries.Add("AllCustomers", new AccessSelect(fields["CustomerId"], fields["LastName"]))` to add another SELECT to the same database. To remove a saved query, call `loaded.Queries.Remove("CustomerLookup")` before saving. Removal also deletes that query's permission records, default navigation entry and supported custom group shortcuts. Renaming preserves its identity, selection, custom shortcut aliases and integer icons. Deleting a query clears its selected shortcuts in the corresponding navigation categories. Clear direct query selections or conflicting category selections before deleting the query.

All saved queries must match the [supported query record layouts](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md). An Access 16 design save can leave an empty VBA project and navigation tables. The writer accepts the qualified empty project, checks its streams and retained permission rows byte for byte, and rejects modules, forms, reports, macros and unrecognized records. No query runs during editing or saving.

Use `As` on an explicit projection to name a field or replace it with a named calculation starting with Byte, Int16, Int32, Yes/No, Currency, Single or Double. For example, suppose `Items.Code` and `Archive.RefId` are Int32 fields. This query adds one to the current codes, leaves archived codes unchanged and orders the combined output by `Output Code`.

```csharp
var code = database.Tables["Items"].Columns["Code"];
var archivedCode = database.Tables["Archive"].Columns["RefId"];
var currentCodes = new AccessSelect(code)
    .As(code, "Output Code", AccessExpression.Parse("=[Code]+1"));
var allCodes = new AccessUnion(currentCodes, new AccessSelect(archivedCode), all: true)
    .OrderBy(code, descending: true);
database.Queries.Add("AllCodes", allCodes);
```

For a plain alias use `new AccessSelect(code).As(code, "Output Code")`. Choose a name distinct from source fields, other aliases and parameters. For integer arithmetic, start with a bracketed Byte, Int16 or Int32 field. Use other bracketed integer fields from the same table or nonnegative Int32 constants. Byte and Int16 calculations produce Int32 results. For example, `=[Units]*[CostInCents]` can use a cost field omitted from the output. Renaming either field updates the modeled SQL. For example, `=[Code]*2+1` scales and offsets a code, `=[Code]\10` gives the integer quotient and `=[Code] Mod 10` gives the remainder. Use spaces only around `Mod`. For integer division and remainder, a positive literal divisor must end the expression or be followed by `+` or `-`. SELECT sorting uses the source field. UNION sorting uses the first branch’s output name. For a form or report, bind the original column and supply the result under its alias. See [saved query bindings](#bind-a-report-to-a-saved-query).

Saved queries can mix Byte, Int16, Int32, Yes/No, Currency, Single and Double fields with `+`, `-` and `*`. A positive integer constant can divide a term with `/`. Integer division and `Mod` yield Int32 for the affected term. For example, `=[Weight]*[Price] Mod 10` produces Int32 while `=[Price]+[Distance] Mod 2` produces Currency. OfficeIMO determines each result type before checking UNION branches and designer bindings. For example, with a Currency price and a Single rate, `=[Price]*[Rate]` produces Double while `=[Price]+[Rate]` produces Currency.

To sort a UNION by the size of a price change, give the calculated field an alias in the first SELECT. With `Price` and `PreviousPrice` in the same table and a Double field named `archivedMagnitude` in the second table, both branches return Double.

```csharp
var change = new AccessSelect(price).As(price, "Magnitude",
    AccessExpression.Parse("=Abs([Price]-[PreviousPrice])"));
var history = new AccessSelect(archivedMagnitude);
var byChange = new AccessUnion(change, history, all: true).OrderBy(price, true);
database.Queries.Add("ByChange", byChange);
```

To sort a UNION by a date component, give the component an alias in the first projection. Use the original column to select the sort key. The second branch supplies a matching Int16 field.

```csharp
var currentYear = new AccessSelect(posted)
    .As(posted, "ReportYear", AccessExpression.Parse("=Year([Posted])"));
var byYear = new AccessUnion(currentYear, new AccessSelect(archivedYear), all: true)
    .OrderBy(posted, descending: true);
database.Queries.Add("ByYear", byYear);
```

For Short Text, `=UCase(Mid(Trim([Title]),2,6))` produces Short Text and `=Len(Right([Title],4))` produces Int32. `Left`, `Right` and `Mid` use literal lengths. `Mid` starts at position one and can omit the length to keep the remaining text. Supply query results under their aliases when preparing a report.

Use `Fix` to truncate, `Int` to round down or `Sgn` to return the sign as an Int16. Functions can wrap the entire field or calculation, including another supported function.

`new AccessSelect(price).As(price, "HalfPrice", AccessExpression.Parse("=[Price]/2"))` can be combined with a Double field in a UNION. When evaluating a report, supply `HalfPrice` as a `double` even though `Price` is Currency. `PrepareReport().RequiredFields` lists the expected types under the output names.

Use `new AccessUnion(first, second, all: true)` to combine two unordered projections and retain duplicate rows. Append another projection with `.Union(third, all: true)`. Each step has its own duplicate policy. All projections must have matching scalar types and no parameters. Omit `all` for distinct rows. To sort the combined output, call `new AccessUnion(first, second).OrderBy(item, descending: true)` with a projected column from `first`. The branches stay unordered. Both `AccessSelect` and `AccessUnion` support `.OrderBy(item).ThenBy(id, descending: true)` to break ties. For a UNION, `.OrderByOrdinal(2, descending: true).ThenByOrdinal(1)` sorts by the second output column and breaks ties with the first. Positions start at one and can be mixed with named keys. Each output column can appear only once. Calling `OrderBy` or `OrderByOrdinal` again replaces the previous ordering. On a loaded database, `Replace` can swap the two branches or change duplicate handling. `Dependencies` lists each distinct source table once.

Use `AccessTotals` to group by one field and name each aggregate. For example, `AccessTotals.GroupBy(orders["SalesMonth"]).Sum(orders["Amount"], "Revenue").Count(orders["OrderId"], "OrderCount")` produces a Currency sum and a count of non-null order IDs. Chain `.Min(orders["Amount"], "LowAmount").Max(orders["Amount"], "HighAmount")` to include the lowest and highest non-null Currency amounts. Supply grouped rows under their output names when evaluating a report. When multiple outputs use one source column, bind text boxes by their output names. Use `GroupBy` and `OrderBy` with different output names to group and sort by two results of the same column. Supply the rows in ascending group order, then ascending detail order within each group. Column-based binding requires a unique output for that column. To change an existing query-bound text box, call `report.Controls["GrossAmount"].Bind("PricedCount")`. The output name is resolved against the current saved query. When changing the record source with `Bind`, named controls require the same output name, source column and result type. Use an explicit column map for a different source when both projections are unambiguous.

```csharp
using var database = AccessDocument.Create();
var orders = database.Tables.Add("Orders").Columns;
orders.Add("SalesMonth", AccessDataType.Int32);
orders.Add("Amount", AccessDataType.Currency);
database.Queries.Add("MonthlyRevenue", AccessTotals.GroupBy(orders["SalesMonth"])
    .Sum(orders["Amount"], "Revenue")
    .Count(orders["Amount"], "PricedCount"));
var summary = new AccessDesign("Monthly revenue").Bind(database.Queries["MonthlyRevenue"])
    .GroupBy("PricedCount", OfficeLength.Points(21)).OrderBy("Revenue")
    .TextBox("GrossAmount", "Revenue", AccessBounds.Points(5, 5, 90, 18))
    .TextBox("PricedOrders", "PricedCount", AccessBounds.Points(100, 5, 80, 18));
database.Reports.Add("Summary", summary);
```

Use these definitions with the same table to save actions, grouped counts and a count crosstab. Saving an action leaves the records untouched.

```csharp
database.Queries.Add("RenameCustomer", AccessAction.UpdateWhereEqual(id, "MatchId", name, "NewName"));
database.Queries.Add("RemoveCustomer", AccessAction.DeleteWhereEqual(id, "MatchId"));
database.Queries.Add("CustomersByName", AccessTotals.GroupBy(name).Count(id, "CustomerCount"));
database.Queries.Add("CustomerCounts", new AccessCrosstab(name, id, id));
database.Queries.Add("RemoteExample", new AccessPassThrough("SELECT 1 AS Example"));
database.Save("CustomersWithQueries.accdb");
```

The pass-through definition stores SQL with an unconfigured ODBC connection. Keep credentials out of query text. On a loaded database you can edit the pass-through itself. Its SQL is opaque, so remove it before editing sibling queries.

## Join two local tables

Use `AccessJoin.Inner` for matches only, `AccessJoin.Left` to keep every row from the first table or `AccessJoin.Right` to keep every row from the second. Match each pair by type. Keys can be Byte, Int16, Int32, AutoNumber, Single, Double, Currency, DateTime, Boolean, Guid or ShortText. AutoNumber matches Int32. ShortText fields can have different widths. For a composite key, append `.AndOn(groups["OfficeId"], items["OfficeId"])` when both tables have an `OfficeId` field. Keep the original table order and use each key field only once. Up to ten pairs can participate. `AndOn` determines matches before an outer join supplies missing values. `WhereEqual` filters the joined rows. Choose the output fields in order. When both tables have a `Title` field, give one of them a distinct output name with `As`.

```csharp
using OfficeIMO;
using OfficeIMO.Access;

using var app = AccessDocument.Create();
var groups = app.Tables.Add("Groups").Columns;
var groupId = groups.Add("Id", AccessDataType.AutoNumber);
var groupTitle = groups.Add("Title", AccessDataType.ShortText, 50);
var items = app.Tables.Add("Items").Columns;
var parent = items.Add("GroupId", AccessDataType.Int32);
var title = items.Add("Title", AccessDataType.ShortText, 80);
var listing = AccessJoin.Left(groupId, parent, title, groupTitle)
    .As(groupTitle, "GroupName")
    .WhereEqual(groupTitle, "WhichGroup")
    .OrderBy(groupTitle)
    .ThenBy(title);
app.Queries.Add("Listing", listing);

var layout = new AccessDesign("Items", OfficeLength.Points(250), OfficeLength.Points(22.5))
    .Bind(app.Queries["Listing"])
    .TextBox("ItemTitle", app.Tables["Items"].Columns["Title"], AccessBounds.Points(0, 0, 90, 18))
    .TextBox("GroupTitle", app.Tables["Groups"].Columns["Title"], AccessBounds.Points(100, 0, 90, 18));
app.Reports.Add("Summary", layout);
app.Save("Items.accdb");
```

`WhereEqual` adds a parameterized `WHERE` condition after the join. A filter on the optional side can exclude unmatched rows. `OrderBy` sets the first sort key and `ThenBy` adds a tie breaker. Both can reference either table.

For `PrepareReport().Evaluate`, supply the already filtered and ordered rows for `Listing` containing `Title` and `GroupName`. Omit the query parameter `WhichGroup`. OfficeIMO stores the join and checks the projected fields. The caller supplies the joined rows. In this left join, a group without an item has a `GroupName` and an explicit null `Title`. Omitting `Title` is an error.

## Application objects

`Forms` and `Reports` contain `AccessDesigner` objects. `Macros` contains standalone `AccessMacro` objects. Both expose catalog identity and native streams through `AccessApplicationObject`. Check `HasDefinition` before using a typed definition. Unrecognized payloads stay opaque.

## Create a bound form and report

Add forms, reports, macros and modules directly to a new database or to a loaded Jet 4 or ACE 12 relational database. Define tables, rows, queries and relationships first. The first application object prepares the native application storage in memory, and later table changes follow the [loaded database rules](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#offline-row-editing).

For an existing relational file, load the complete database with application decoding enabled, and save and reload pending changes before adding the first object. OfficeIMO keeps the existing table, relationship and query identifiers. This requires local tables, built-in permissions and supported local query definitions.

Application edits reserve recovery space for the source, the staged file, the reopened copy and any retained undo snapshots. The default budget is 64 MiB. For larger applications, set `MaxRecoveryBytes` on `AccessLoadOptions` when loading the file, or on `AccessCreateOptions` for a new database. Operations that take `OfficeVbaEditOptions` use its `MaxRecoveryBytes` instead when you pass it.

Positions and sizes are `OfficeLength` values, so you can use points, inches or millimeters. Each bound text box takes an `AccessColumn` from the same table. The form binds its Done button to a named macro. Saving stores the binding without executing it.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="DesignObjects" -->
```csharp
using var database = AccessDocument.Create();
var batches = database.Tables.Add("Batches");
batches.Columns.Add("Item", AccessDataType.ShortText, 120);
batches.Columns.Add("GroupId", AccessDataType.Int32);
batches.Columns.Add("Units", AccessDataType.Int32);

var item = batches.Columns["Item"];
var layout = new AccessDesign("Batch items", OfficeLength.Inches(5), OfficeLength.Inches(1))
    .Label("Title", "Item name", AccessBounds.Points(5, 6, 55, 18))
    .TextBox("ItemText", item, AccessBounds.Points(70, 6, 140, 18));

database.Reports.Add("ItemsReport", layout);
layout.Button("Done", "Finish", AccessBounds.Points(240, 6, 70, 18));
var itemsForm = database.Forms.Add("ItemsForm", layout);
var stopReview = database.Macros.Add("StopReview", AccessMacroAction.StopMacro);
itemsForm.BindMacro(AccessEventKind.Click, stopReview, "Done");
itemsForm.BindMacro(AccessEventKind.Load, stopReview);
itemsForm.BindMacro(AccessEventKind.KeyDown, stopReview, "ItemText");
itemsForm.BindMacro(AccessEventKind.BeforeUpdate, stopReview, "ItemText");
database.Save("Directory.accdb");
```
<!-- /powerforge:code -->

Use `database.Forms.Remove("ItemsForm")` or `database.Reports.Remove("ItemsReport")` to remove a simple designer without code-behind in a qualified application created by OfficeIMO. The operation removes the controls and their event bindings. The record source, standalone macros and any same-named object in the other collection remain available. Save the document to persist the removal.

For a designer with a class, `Remove` refuses to discard code. Pass `removeCodeBehind: true` to remove the designer, event bindings and class together. The application must contain only [qualified designer classes](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#event-procedures-retained-by-layout-edits) with matching, reference-free handlers. The option is rejected for a designer without a class.

This example adds a separate review form to the saved directory, binds an inert Click handler and removes the form and its class from a second copy.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="DesignerClass" -->
```csharp
using var directory = AccessDocument.Load("Directory.accdb");
var review = directory.Forms.Add("Review", new AccessDesign("Review", OfficeLength.Points(250), OfficeLength.Points(40))
    .Label("Title", "Review items", AccessBounds.Points(5, 5, 100, 18)));
review.CodeBehind("Private Sub Title_Click()\r\nEnd Sub\r\n");
review.BindProcedure(AccessEventKind.Click, "Title");
var options = new AccessSaveOptions { RequireResolvedDesignerEvents = true };
directory.Save("WithReview.accdb", options);

using var copy = AccessDocument.Load("WithReview.accdb");
copy.Forms.Remove("Review", removeCodeBehind: true);
copy.Save("WithoutReview.accdb");
```
<!-- /powerforge:code -->

To set the keyboard order on a simple Jet 4 or ACE 12 form, list each text box, button and check box in the section exactly once. Leave out static labels. You can set the order when creating the form or later through `EditLayout`.

```csharp
var contacts = database.Tables["Contacts"].Columns;
var entry = database.Forms.Add("ContactEntry", new AccessDesign("Contact", OfficeLength.Points(300), OfficeLength.Points(45))
    .FormSections(OfficeLength.Points(30), OfficeLength.Points(30))
    .TextBox("SurnameBox", contacts["Surname"], AccessBounds.Points(5, 5, 110, 18))
    .TextBox("FirstNameBox", contacts["FirstName"], AccessBounds.Points(130, 5, 110, 18))
    .CheckBox("ActiveBox", contacts["Active"], AccessBounds.Points(255, 5, 18, 18))
    .Button("Back", "Back", AccessBounds.Points(5, 5, 70, 18), AccessSection.FormFooter)
    .Button("NextContact", "Next", AccessBounds.Points(90, 5, 70, 18), AccessSection.FormFooter)
    .TabOrder("FirstNameBox", "SurnameBox", "ActiveBox")
    .TabOrder(AccessSection.FormFooter, "NextContact", "Back"));
var order = entry.GetTabOrder();
var footerOrder = entry.GetTabOrder(AccessSection.FormFooter);
entry.EditLayout(layout => layout.TabOrder("SurnameBox", "FirstNameBox", "ActiveBox"));
```

`TabOrder` and `GetTabOrder` default to Detail. Pass `AccessSection.FormHeader` or `AccessSection.FormFooter` to set or read either section independently. This example uses a Yes/No `Active` field. `GetTabOrder()` rejects an ambiguous order, including several controls with no saved indexes. Supply a complete order through `EditLayout` to assign missing indexes. Tab order leaves the control positions and drawing order unchanged. After setting the order, change `Bounds`, the section `Height` and `Width` to adjust the layout without resetting the keyboard sequence.

Continue with the `Batches` table and `item` column from [Create a bound form and report](#create-a-bound-form-and-report). Display the group number in the header and a total in the footer. Positions are relative to each section.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="GroupReport" -->
```csharp
var group = database.Tables["Batches"].Columns["GroupId"];
var grouped = new AccessDesign("Items by group")
    .ReportSections(headerHeight: OfficeLength.Points(24), footerHeight: OfficeLength.Points(21))
    .Label("Cover", "Stock by batch", AccessBounds.Points(5, 1, 120, 20), AccessSection.ReportHeader)
    .CalculatedTextBox("GrandTotal", AccessExpression.Parse("=Sum([Units])"),
        AccessBounds.Points(140, 1, 120, 18), AccessSection.ReportFooter)
    .PageSections(headerHeight: OfficeLength.Points(24), footerHeight: OfficeLength.Points(18))
    .Label("PageTitle", "Inventory", AccessBounds.Points(5, 1, 100, 20), AccessSection.PageHeader)
    .CalculatedTextBox("PageNote", AccessExpression.Parse("=\"Page \" & [Page] & \" of \" & [Pages]"),
        AccessBounds.Points(5, 1, 90, 15), AccessSection.PageFooter)
    .KeepDetailTogether()
    .GroupBy(group, headerHeight: OfficeLength.Points(24), footerHeight: OfficeLength.Points(19.5),
        keepTogether: AccessGroupKeepTogether.WithFirstDetail)
    .OrderBy(database.Tables["Batches"].Columns["Units"])
    .Label("GroupEnd", "End of batch", AccessBounds.Points(6, 0.5, 110, 17), AccessSection.GroupFooter)
    .CalculatedTextBox("GroupTotal", AccessExpression.Parse("=Sum([Units])"),
        AccessBounds.Points(140, 1, 120, 18), AccessSection.GroupFooter)
    .TextBox("GroupNumber", group, AccessBounds.Points(10, 1, 100, 20), AccessSection.GroupHeader)
    .TextBox("ItemText", item, AccessBounds.Points(10, 1, 140, 18));
database.Reports.Add("GroupedItems", grouped);
database.Save("Grouped.accdb");
```
<!-- /powerforge:code -->

In a bound report, `Paginate` supplies `[Page]` and `[Pages]` to the page header and footer. The page number starts at one and advances once per sheet, including when records flow across several columns. Leave these references out of the input rows. If a control or source field uses a referenced name, rename the control or alias the field first. Page expressions can use the supplied clock and culture. They cannot read row fields or aggregates.

Use `[Page]` alone for streaming output. A reference to `[Pages]` sets `plan.RequiresPageCount` to `true`. Pagination then reads the records once and buffers the fixed-height page bodies before returning the first page. It throws `InvalidOperationException` if the buffer exceeds 10,000 pages, 100,000 sections and controls combined, or four million UTF-16 code units of text.

For a form with only calculated controls, use `new AccessDesign("Items").Bind(database.Tables["Batches"]).CalculatedTextBox("UnitPair", AccessExpression.Parse("=[Units]*2"), AccessBounds.Points(5, 5, 120, 18))`. Saving writes the expression as the control source. To calculate a value in your application, supply the inputs explicitly as shown below.

Use `KeepDetailTogether()` to move a Detail section to the next page when its full height will not fit. The group setting controls where the group starts. To allow a page break in the empty space below the last control again, call `database.Reports["GroupedItems"].EditLayout(layout => layout.KeepDetailTogether(false))`.

To change an existing total in a Jet 4 or ACE 12 database, set `database.Reports["GroupedItems"].Controls["GroupTotal"].Expression = AccessExpression.Parse("=Max([Units])")`. Use `Bind` on the control to replace a supported calculation with a field from the same table. Expressions outside the supported grammar are protected from both edits.

To move and resize an existing control on a simple Jet 4 or ACE 12 designer, set `database.Forms["ItemsForm"].Controls["ItemText"].Bounds = AccessBounds.Points(75, 8.5, 130, 19)` before saving. Bounds must fit within the owning section. To resize the form itself, set `form.Width` and `form.Sections[AccessSection.Detail].Height`. Enlarge a section before moving controls into the new space. Move controls inside the new bounds before shrinking it.

For a [supported table-bound desktop report](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#report-section-evaluation), setting `report.Controls["Product"].Bounds` can move a text box even when Access omitted a zero top coordinate. The editor checks the saved column and page dimensions. Set the section `Height` and the report `Width` to resize the layout.

Omit the control name to bind the form or report itself. Pass `null` as the expression to clear a binding. Read `EventBindings` on a designer node and use `Kind` to identify the event without parsing its name.

Each addition takes a snapshot of the layout. Later changes to the layout leave the saved report definition unchanged.

## Show a Yes/No field

Bind a two-state check box to a Boolean column. Supply `true` or `false` for static form previews and report sections. The label is a separate control.

```csharp
using var application = AccessDocument.Create();
var available = application.Tables.Add("Items").Columns.Add("InStock", AccessDataType.Boolean);
var design = new AccessDesign("Items", OfficeLength.Points(150), OfficeLength.Points(45))
    .CheckBox("Available", available, AccessBounds.Points(6, 6, 15.75, 15.75))
    .Label("Title", "In stock", AccessBounds.Points(24, 6, 100, 15.75));
var form = application.Forms.Add("Inventory", design);
var row = new AccessRowValues { ["InStock"] = true };
var preview = form.CreateFormPreview(new[] { row });
```

### Read a report saved by Access

For a supported table-bound report saved by Access 16, call `report.PrepareReport()` and `report.ReadPageSettings()`. Supply the table rows in group and detail order to `plan.Paginate`. For unordered input, use `var ordered = plan.SortRows(rows, maxRows: 10000);` and pass `ordered` to `Paginate` or `Evaluate`. This buffers a snapshot and fails if the input exceeds your limit. The [report layout profile](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#report-section-evaluation) covers classless expanded reports with a text box template, including labels, calculated text boxes and grouped totals. Preparing the report leaves the saved printer and designer records unchanged.

### Preview forms and reports with event bindings

By default, form previews require an event-free layout. To inspect the stored controls of a simple Jet 4 or ACE 12 form with a named macro or qualified VBA handlers, set `Mode = AccessPreviewMode.StoredLayout` in the `AccessPreviewOptions` passed to `CreateFormPreview`. The preview uses the supplied values even if an Open handler would cancel the form. It never runs a handler or macro.

```csharp
var customer = database.Forms["CustomerEditor"];
var values = new AccessRowValues { ["Company"] = "Atelier", ["City"] = "Łódź" };
var drawing = customer.CreateFormPreview(new[] { values }, new AccessPreviewOptions {
    Mode = AccessPreviewMode.StoredLayout
});
```

For a simple bound report with qualified event bindings, pass the same options to `report.PrepareReport` and supply the report rows to `plan.Paginate`. For an unbound report, pass them to `report.CreateUnboundReportPage`. Both methods validate the bindings before rendering. An unresolved macro or an unmatched handler blocks the preview.

## Change controls in an existing layout

In a simple Jet 4 or ACE 12 application with code-behind, `EditLayout` can add or remove controls and paired form, report and page sections when every module is a bound designer class containing only [supported event procedures](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#native-vba-persistence). You can also change the form view, report grouping and detail ordering. Use `form.EditLayout(layout => layout.Bind(database.Queries["SelectedItems"]))` to change the record source. Without a field map, an existing binding requires the current local table in the first projection and every field the layout needs. To return to the table, use `form.EditLayout(layout => layout.Bind(database.Tables["Items"]))`. Each procedure must match a form, report or control bound to `[Event Procedure]`, including its argument list. [Supported event bindings](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#native-vba-persistence) to named macros stay attached to their controls or designer. Keep controls bound to event procedures. For a control bound to a named macro, clear its event with `SetEventBinding` before removing the control or its section. The callback receives a snapshot. All changes to the layout apply together once the callback returns successfully.

To change tables, map each referenced column to a distinct column of the same type. This example moves a form that uses two fields to a saved query whose first projection comes from `Archive`.

```csharp
var current = database.Tables["Items"].Columns;
var archive = database.Tables["Archive"].Columns;
var mapping = new Dictionary<AccessColumn, AccessColumn> {
    [current["Item"]] = archive["ProductName"],
    [current["Active"]] = archive["Enabled"]
};
database.Forms["Inventory"].EditLayout(layout =>
    layout.Bind(database.Queries["SelectedItems"], mapping));
```

Use the same overload with a table to bind directly. The map applies to bound controls, calculations, groups and detail ordering. Quoted text and page expressions stay unchanged.

To switch the monthly report to another saved query, map the result names. This works even when both measures come from the same column. Here `History` supplies Currency and Int32 outputs named `Gross` and `Entries`.

```csharp
database.Reports["Summary"].EditLayout(layout => layout.Bind(
    database.Queries["History"],
    new Dictionary<string, string> {
        ["Revenue"] = "Gross",
        ["PricedCount"] = "Entries"
    }));
```

Include each required field once. Names are case-insensitive. Targets must be distinct and have the same result types as their sources. To move to a table, supply its column names as the target values.

A static form or report can acquire its first source with `Bind`. To clear the source with `Unbind()`, first remove all bound and calculated controls, grouping and ordering.

```csharp
database.Reports["GroupedItems"].EditLayout(layout => layout
    .RemoveControl("GroupEnd")
    .Label("TotalLabel", "Units in batch", AccessBounds.Points(6, 0.5, 110, 17), AccessSection.GroupFooter)
    .CalculatedTextBox("UnitPair", AccessExpression.Parse("=[Units]*2"), AccessBounds.Points(160, 1, 120, 18)));
```

Use `RemoveGrouping()`, `RemoveReportSections()` or `RemovePageSections()` to remove those sections and all their controls. The Detail section and record source remain. Check the [layout editing requirements](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#native-vba-persistence) before editing a database from another producer.

## Preview a form

Use `OfficeIMO.Drawing` from the existing Core dependency. The drawing shows one Detail section in points, along with any form header and footer. Supply a record for the bound table, SELECT, two-table join or UNION. `AccessPreviewOptions` sets the culture, the clock used by date expressions, the font and combo box labels. The preview never fetches a record or invokes a button.

On Jet 4 and ACE 12, bind a text box directly to a Short Text, Byte, Int16, Int32, AutoNumber, Single, Double, Date/Time or Currency column in a form or report. Supply Single values as `float` and Double values as `double`. Direct bindings retain their precision during evaluation and display up to 7 and 15 significant digits respectively. The drawing uses the supplied culture for dates, times and currency symbols. Values on 30 December 1899 display as times, including midnight. Midnight on any other day displays as a date. Other timestamps show both parts. Report evaluation keeps the original DateTime and decimal values, including all four fractional digits of Currency.

```csharp
var fields = database.Tables["Batches"].Columns;
var card = database.Forms.Add("StockCard", new AccessDesign("Stock", OfficeLength.Points(360), OfficeLength.Points(72))
    .Label("Title", "Item", AccessBounds.Points(6, 3, 60, 20))
    .TextBox("Product", fields["Item"], AccessBounds.Points(75, 3, 160, 20))
    .CalculatedTextBox("Doubled", AccessExpression.Parse("=[Units]*2"), AccessBounds.Points(240, 3, 90, 20))
    .Button("Done", "Done", AccessBounds.Points(260, 40, 70, 24)));

var drawing = card.CreateFormPreview(
    new[] { new AccessRowValues { ["Item"] = "Długopis & papier", ["Units"] = 12 } },
    new AccessPreviewOptions { Culture = System.Globalization.CultureInfo.GetCultureInfo("pl-PL") });
var svg = drawing.ToImage(new OfficeImageExportOptions {
    Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeSvgSizeUnit.Point
});
File.WriteAllBytes("stock.svg", svg.Bytes);
```

To add a lookup to a new Jet 4 or ACE 12 form, bind an Int32 field to a local key and a Short Text label. The lookup is stored as a two-column SELECT. Use `SetLookup` on the control to change the lookup without changing the bound field.

```csharp
var contacts = document.Tables["Contacts"].Columns;
var choices = document.Tables["Groups"].Columns;
var editor = document.Forms.Add("MemberEditor", new AccessDesign("Members")
    .ComboBox("GroupChoice", contacts["GroupId"], choices["Id"], choices["Label"],
        AccessBounds.Points(6, 6, 150, 18)));
```

The static preview of a supported classless, event-free form shows each bound key by default. Pass one entry in `Lookups` per distinct pair of key and display fields. Controls sharing that pair reuse the same labels. To show labels instead, supply the saved lookup columns and a map of keys to labels. The preview never runs the lookup query.

```csharp
var groups = document.Tables["Groups"].Columns;
var labels = new Dictionary<int, string?> { [42] = "North" };
var lookup = new AccessComboBoxLookup(groups["Id"], groups["Label"], labels);
var record = new AccessRowValues { ["DisplayName"] = "Example", ["GroupId"] = 42 };
var drawing = document.Forms["BoundForm2"].CreateFormPreview(
    new[] { record }, new AccessPreviewOptions { Lookups = new[] { lookup } });
```

For an unbound form with labels, buttons or supported embedded images, use `form.CreateFormPreview()`. The [preview profile](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#static-form-preview) describes control styles and unsupported layouts.

### Preview several records

Forms default to `AccessFormView.Continuous`. Use `FormView(AccessFormView.Single)` on the design for a single record. For an existing simple form, use `form.EditLayout(d => d.FormView(AccessFormView.Continuous))` to change the view.

The following example uses the `Batches` table above. Each supplied row adds one Detail section. The header and footer appear once. The zero-based `CurrentRecordIndex` defaults to the first row. Here the header shows the second item and the footer sums both quantities to 18. Fixed controls use coordinates relative to their own section. Choose a nonempty window of up to 1,000 rows and 10,000 control instances.

```csharp
var list = database.Forms.Add("StockList", new AccessDesign("Items", OfficeLength.Points(240), OfficeLength.Points(36))
    .FormView(AccessFormView.Continuous)
    .FormSections(headerHeight: OfficeLength.Points(27), footerHeight: OfficeLength.Points(30))
    .Label("Heading", "Inventory", AccessBounds.Points(6, 3, 150, 21), AccessSection.FormHeader)
    .TextBox("SelectedItem", database.Tables["Batches"].Columns["Item"], AccessBounds.Points(155, 3, 65, 21), AccessSection.FormHeader)
    .CalculatedTextBox("Total", AccessExpression.Parse("=Sum([Units])"), AccessBounds.Points(6, 3, 140, 24), AccessSection.FormFooter)
    .Button("Done", "Done", AccessBounds.Points(155, 3, 65, 24), AccessSection.FormFooter)
    .TextBox("Product", database.Tables["Batches"].Columns["Item"], AccessBounds.Points(6, 6, 140, 24))
    .TextBox("Quantity", database.Tables["Batches"].Columns["Units"], AccessBounds.Points(155, 6, 65, 24)));
var supplied = new[] {
    new AccessRowValues { ["Item"] = "Długopis", ["Units"] = 12 },
    new AccessRowValues { ["Item"] = "Papier", ["Units"] = 6 }
};
var inventory = list.CreateFormPreview(supplied, new AccessPreviewOptions { CurrentRecordIndex = 1 });
```

## Render an unbound report

Use `CreateUnboundReportPage` for a static report with labels in Detail and optional page sections. The method places Detail once. Supply paper geometry explicitly or read the saved printer settings from a supported report.

```csharp
using var database = AccessDocument.Load("objects-jet4.mdb");
var report = database.Reports["FixtureReport"];
var page = report.CreateUnboundReportPage(report.ReadPageSettings());
var drawing = page.CreateDrawing();
```

The same call supports the expanded label template in `objects-ace12.accdb`. Desktop reports retain the saved font, size and text color. To move a label before creating the page, set `report.Controls["Label0"].Bounds = AccessBounds.Points(15, 6.4, 175, 25)`. Positions are relative to the owning section. Set `report.Width` and `report.Sections[AccessSection.PageHeader].Height` to change the report width and header height. Enlarge a section before moving a label into the new space. Move labels inside a smaller rectangle before shrinking the section. The page retains the labels and placement from the time of the call. A later caption edit appears on the next page you create. Use `PrepareReport` for a report that requires records.

## Bind a report to a saved query

Add the query before the first form or report, then bind the layout to it. Use the table columns selected by the query to define controls.

```csharp
using var app = AccessDocument.Create();
var products = app.Tables.Add("Products");
var title = products.Columns.Add("Item", AccessDataType.ShortText, 120);
var region = products.Columns.Add("Region", AccessDataType.Int32);
app.Queries.Add("RegionalItems", new AccessSelect(title).WhereEqual(region, "WhichRegion"));
var report = app.Reports.Add("Listing", new AccessDesign("Items")
    .Bind(app.Queries["RegionalItems"])
    .TextBox("Product", app.Tables["Products"].Columns["Item"], AccessBounds.Points(0, 0, 120, 18)));

var listing = report.PrepareReport();
var results = new[] { new AccessRowValues { ["Item"] = "Pear" } };
foreach (var section in listing.Evaluate(results))
    Console.WriteLine(section.Values["Product"]);
```

When `listing.IsQuery` is true, supply the results for `listing.RecordSource`. The caller handles parameters and filtering. For example, a saved `SELECT Id, DisplayName FROM Contacts WHERE Id=[pId]` with a declared Long parameter accepts supplied results under `Id` and `DisplayName`. The same binding works for a form with one supplied result row. See [saved query bindings](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#saved-query-bindings).

Table names, saved query names and field names may contain internal spaces. Use brackets around the full name in expressions, for example `=Sum([Units sold])`. If a column name contains non-ASCII characters, give it an ASCII output alias such as `new AccessSelect(count).As(count, "Units received")` for the column `Ilość`.

When a field has an alias, pass its original column to `TextBox`, `CheckBox`, `GroupBy` or `OrderBy`. Use the alias in bracketed control expressions and supplied rows. A result from a calculated query column already contains the calculation. The preview displays that value directly.

For a UNION, use the first projection’s columns for controls and its output names for supplied rows. The following report displays current and archived items under the alias `Product name`. Each branch must project matching field types in the same order.

```csharp
using var database = AccessDocument.Create();
var current = database.Tables.Add("Stock").Columns.Add("Item", AccessDataType.ShortText, 80);
var archived = database.Tables.Add("Archive").Columns.Add("Description", AccessDataType.ShortText, 80);
var legacy = database.Tables.Add("Legacy").Columns.Add("OldName", AccessDataType.ShortText, 80);
var sources = new AccessUnion(new AccessSelect(current).As(current, "Product name"), new AccessSelect(archived), all: true)
    .Union(new AccessSelect(legacy), all: true);
database.Queries.Add("Inventory", sources);
var layout = new AccessDesign("Items").Bind(database.Queries["Inventory"])
    .TextBox("Product", database.Tables["Stock"].Columns["Item"], AccessBounds.Points(0, 0, 120, 18));
var inventory = database.Reports.Add("Combined", layout).PrepareReport();
var rows = new[] { new AccessRowValues { ["Product name"] = "Pear" }, new AccessRowValues { ["Product name"] = "Apple" } };
foreach (var section in inventory.Evaluate(rows))
    Console.WriteLine(section.Values["Product"]);
```

Supply the final query result. The evaluator preserves supplied duplicates for either UNION form and does not execute the query.

## Evaluate report sections

Use `=IIf([Product]="Paper","Office","Other")` to compare a General Legacy Short Text field with a literal. You can also compare two such fields directly.

Use `=Min([Product])` or `=Max([Product])` in a footer for General Legacy Short Text containing ASCII letters, digits, spaces and underscores. Both ignore Null and keep the first spelling when case or trailing spaces differ.

Load `Grouped.accdb` into `database` or continue with the grouped report above. Use `plan.SortRows` to buffer and sort unordered input up to a row limit. To stream input directly, supply rows ordered by `GroupId`, then `Units`, with nulls first. `OrderBy` stores a native detail sort level. Without it, Access can rearrange rows with the same group key. The streaming evaluator checks the supplied order. For General Legacy Short Text group and detail keys, use ASCII letters, digits, spaces and underscores. Case and trailing spaces do not split groups. Underscores sort before digits, followed by letters. The supplied display culture does not change this order. The plan checks the report before reading any data. Each section exposes its layout and the values keyed by control name.

Group and detail sort keys can be Byte, Int16, Int32, AutoNumber, Single, Double, Date/Time or Currency. For example, `.GroupBy(fields["RecordedAt"], OfficeLength.Points(21)).OrderBy(fields["Price"])` groups by exact timestamp and sorts prices within each group. `section.GroupKey` returns an `int` (including widened Byte and Int16), `double`, `DateTime`, `decimal` or null. Use `plan.RequiredFields` to check the declared types.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="EvaluateReport" -->
```csharp
var plan = database.Reports["GroupedItems"].PrepareReport();
var records = plan.SortRows(new[] {
    new AccessRowValues { ["GroupId"] = 2, ["Item"] = "Plum", ["Units"] = 7 },
    new AccessRowValues { ["GroupId"] = 1, ["Item"] = "Pear", ["Units"] = 12 },
    new AccessRowValues { ["GroupId"] = 1, ["Item"] = "Apple", ["Units"] = 4 }
}, maxRows: 100);
foreach (var section in plan.Evaluate(records)) {
    if (section.Section == AccessSection.GroupFooter)
        Console.WriteLine(section.Values["GroupTotal"]); // 16, then 7
    if (section.Section == AccessSection.ReportFooter)
        Console.WriteLine(section.Values["GrandTotal"]); // 23
}
```
<!-- /powerforge:code -->

The plan snapshots the layout and does not open a database or execute saved queries. Evaluation streams results, so an invalid later row can fail after earlier sections have been returned. Finish enumeration before publishing output. Use `plan.RequiredFields` to project the input columns, including fields used only in expressions, grouping or ordering. Use `plan.PageHeader` and `plan.PageFooter` to inspect the repeating sections.

### Draw report pages

To save margins on a new Jet 4 or ACE 12 report, add `.PageMargins(OfficeLength.Inches(0.25))` to its `AccessDesign`. For a report that supports structural editing, call the same method inside `report.EditLayout`. Supply the sheet when you paginate, for example with `report.ReadPageSettings(OfficePageSizes.A4)`.

For a loaded Jet 4 or ACE 12 report, `report.ReadPageSettings()` reads the oriented sheet size and margins from the file. It supports the 116 standard Windows paper codes from 1 through 118, excluding reserved values 48 and 49. Explicit dimensions take precedence over a paper code. See the [supported paper codes](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#fixed-height-report-pages) for exact coverage. No printer is needed. If only margins are available or you want a different sheet, use `report.ReadPageSettings(OfficePageSizes.A4)`. Reports without saved margins require explicit settings. Reading the sheet size is independent of whether the report supports pagination.

Use the plan and records above. This example uses A4 with quarter-inch margins and returns one SVG string per page. Complete enumeration before saving the output so that a later invalid row cannot leave a partial report.

<!-- powerforge:code source="Build/DocumentationExamples/Access/Program.cs" region="DrawReport" -->
```csharp
var paper = new AccessReportPageSettings(OfficePageSizes.A4, margin: OfficeLength.Points(18));
var pages = plan.Paginate(records, paper);
var drawings = new System.Collections.Generic.List<string>();
foreach (var page in pages) {
    var drawing = page.CreateDrawing();
    var svg = drawing.ToImage(new OfficeImageExportOptions {
        Format = OfficeImageExportFormat.Svg, SvgSizeUnit = OfficeIMO.Drawing.OfficeSvgSizeUnit.Point
    });
    drawings.Add(System.Text.Encoding.UTF8.GetString(svg.Bytes));
}
```
<!-- /powerforge:code -->

`OfficeIMO.Workflows` adds `SaveAsPdf`, `SaveAsHtml` and `SaveAsImages` to the page sequence, along with `ToPdf`, `ToHtml` and `ToImages`. See [Export an Access report](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Workflows/README.md#export-an-access-report).

For direct PNG output from a drawing, supply the matching TrueType font bytes in `arialBytes`. The drawing uses points, so a scale of 96/72 produces a 96 dpi preview. Reuse the image options for each page.

```csharp
var options = new OfficeIMO.OfficeImageExportOptions {
    Format = OfficeIMO.OfficeImageExportFormat.Png,
    Scale = 96d / 72,
    LossPolicy = OfficeIMO.OfficeLossPolicy.Fail
};
options.Fonts.Add("Arial", arialBytes);
var images = new System.Collections.Generic.List<byte[]>();
foreach (var page in pages) {
    var image = page.CreateDrawing().ToImage(options);
    images.Add(image.Bytes);
}
```

Each `page.Sections` entry supplies `Left`, `Top` and visible `Height` and the evaluated `Content`. Add a control’s local coordinates to the placement’s left and top to get its position on paper. The report header precedes the first page header. The report footer follows the last group. See the [fixed-height layout limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#fixed-height-report-pages).

### Print a report in columns

For a fixed-height label sheet, choose the order in which records fill the page. Omit `itemWidth` and `itemHeight` to use the report width and Detail height. The example uses an ungrouped `Items` plan and supplied records with controls that fit a 175 × 90 point cell.

```csharp
var columns = new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross,
    columnSpacing: OfficeLength.Points(15), rowSpacing: OfficeLength.Points(6), itemWidth: OfficeLength.Points(175), itemHeight: OfficeLength.Points(90));
OfficeLength margin = OfficeLength.Points(18);
var sheet = new AccessReportPageSettings(OfficePageSizes.A4, margin, margin, margin, margin, columns);
var pages = plan.Paginate(records, sheet);
```

For grouped reports, `DownThenAcross` places group headings, records and subtotals in the same column when they fit and the group uses `WholeGroup`. Make sure the heading and subtotal controls fit the column width. Use `AccessReportColumnOrder.AcrossThenDown` to fill each row first and give each group a separate heading and subtotal across the sheet.

The parameterless `report.ReadPageSettings()` also reads the saved grid. The overload accepting a paper size reads margins only. Supplying settings to `Paginate` leaves the database unchanged.

### Save margins and columns

Use `report.PaperSize(AccessPaperSize.Letter)` to switch a supported desktop report to US Letter. This changes the paper code and any active standard printer form name together. It keeps the orientation, margins and column layout. The report must fit the new sheet. A custom printer form or explicit dimensions prevent the change.

Use `PageOrientation` on an unbound Jet 4 or ACE 12 desktop label report or a supported table-bound report with an expanded text box template and both saved printer modes. A compact Jet 4 label report bound to a local table can also use its single ANSI printer mode, including when its class has [supported handlers](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#native-vba-persistence). The method keeps the paper size, named margins and column settings. It rejects a change that would clip a section. Read the updated dimensions before making further layout changes.

```csharp
using var database = AccessDocument.Load("objects-ace12.accdb");
var report = database.Reports["FixtureReport"];
report.PageOrientation(OfficeIMO.OfficePageOrientation.Landscape);
var page = report.CreateUnboundReportPage(report.ReadPageSettings());
database.Save("landscape.accdb");
```

On a supported Jet 4 or ACE 12 desktop report, `PageSettings` updates margins and columns while retaining the saved printer, paper size and orientation. This includes [expanded table-bound layouts](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#report-section-evaluation) with text boxes and grouped totals. For example, the Jet 4 designer sample fits two columns with explicit cell dimensions.

```csharp
using var database = AccessDocument.Load("designer-jet4.mdb");
var report = database.Reports["BoundReport"];
var paper = report.ReadPageSettings();
var columns = new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross,
    columnSpacing: OfficeLength.Points(15), rowSpacing: OfficeLength.Points(6), itemWidth: OfficeLength.Points(250), itemHeight: OfficeLength.Points(90));
report.PageSettings(new AccessReportPageSettings(paper.PageSize,
    OfficeLength.Points(20), OfficeLength.Points(24), OfficeLength.Points(25), OfficeLength.Points(26), columns));
database.Save("labels.mdb");
```

Omit the columns argument to restore ordinary single-column printing. To change only the margins of a multi-column sheet, pass `paper.Columns` as the last argument. Classless Jet 4 reports with matching additive properties, such as `FixtureReport` in `objects-jet4.mdb`, can also use this method. If both ANSI and Unicode printer modes are present, they must agree on paper geometry. Unresolved designer changes block the edit.

## Evaluate a control expression

Parse once and supply the values for each evaluation. The expression can come from a text box's `ControlSource` when it starts with `=`. A missing value raises an error. Supply `null` or `DBNull.Value` for Access Null.

```csharp
var expression = AccessExpression.Parse(
    "=IIf([Units] >= [Minimum], Trim([Item]) & \" (\" & [Units] & \")\", \"Low stock\")");
var context = new AccessExpressionContext(
    System.Globalization.CultureInfo.GetCultureInfo("en-US"),
    new DateTime(2024, 12, 23),
    fields: new AccessRowValues { ["Item"] = " Paper ", ["Units"] = 15 },
    parameters: new AccessRowValues { ["Minimum"] = 10 });

var label = expression.Evaluate(context); // Paper (15)
```

The [expression profile](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#scalar-control-expressions) lists supported functions, value types and limits. Loading and saving never evaluate expressions. Evaluation has no connection to Access, a query provider, VBA or the current system clock.

A report footer can summarize Date/Time components. For example, `=Min(Year([RecordedAt]))` gives the earliest recorded year and `=Avg(Hour([RecordedAt])*60+Minute([RecordedAt]))` averages the minutes past midnight. Each date function takes one bracketed Date/Time field. Both examples skip Null timestamps.

Use `=UCase(Left(Trim([Title]),3))` to show the first three characters of a Short Text field in uppercase. `Mid([Title],2)` returns everything after the first UTF-16 code unit. Text functions preserve Null. In a report footer, `=Sum(Len(Trim([Title])))` totals the lengths after trimming ordinary spaces and skips Null titles. Use `=Sum(Len(Mid(Trim([Title]),2,3)))` to count up to three characters per title starting at position two. `=Max(Right([Title],2))` compares two-character suffixes in the supported General Legacy order. A slice that splits a surrogate pair raises `NotSupportedException`.

Use `=First(UCase(Trim([Title])))` for the first title in uppercase. Reports and continuous forms use their supplied culture for each row. When building a standalone scope, pass `AccessAggregateScope.ForExpressions(expressions, rows, culture)` to use the same casing rules. Omitting the culture uses invariant casing. Evaluating the resulting summary with a different display culture leaves the collected text unchanged.

Use `=Format(Sum([Amount]),"Currency")` for a report total or `=Format([ReceivedOn],"General Date")` for a timestamp. Use `=Format([InStock],"Yes/No")` for English or Polish availability labels. Named formats use the culture supplied to the evaluation context. The [expression support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#scalar-control-expressions) lists the available masks.

Use `=DateValue([ReceivedOn])=Date()` to compare calendar days or `=TimeValue([ReceivedOn])<TimeSerial(9,0,0)` to identify arrivals before 9 AM. Supply typed `DateTime` values. When ordering historical report rows, use Access serial order. For example, on 29 December 1899, 08:00 sorts before 06:00. Extracting the time with `TimeValue` gives ordinary clock order.

Use `=Format([Amount],"0.00;(0.00);""paid"";""unknown""")` to put negative balances in parentheses, show `paid` for amounts that round to zero and show `unknown` for Null. Double the quotes around literal labels inside the Access expression. Leave the negative section empty to keep the default minus sign.

Use `=Format([ReceivedOn],"d mmmm yyyy")` for a day with a localized month name, or `=Format([ReceivedOn],"yyyy-mm-dd hh:nn:ss")` for a 24-hour timestamp. In `h:mm AM/PM` the `mm` after the hour means minutes. In `dd/mm/yyyy` it means the month. The supplied culture determines the separators for `/` and `:`. See the [supported masks](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#scalar-control-expressions).

To show a due date one month after receipt, supply an unspecified local `DateTime` for `ReceivedOn`. Adding a month to January 31 clips the result to the last day of February. `DateDiff` counts calendar boundaries, so two timestamps a minute apart can span a day. For weekly reports, `=DateDiff("ww",[Opened],[Closed],2)` counts Mondays crossed. Use `=DateDiff("w",[Opened],[Closed])` to count complete seven-day spans between dates. `=Weekday([Opened],2)` numbers Monday as day 1. To label calendar weeks, use `=DatePart("ww",[Opened],2,2)`. Weeks begin on Monday and the first week contains at least four days of the new year. A date at the end of December can therefore fall in week 1.

```csharp
var due = AccessExpression.Parse(@"=Format(DateAdd(""m"",1,[ReceivedOn]),""yyyy-mm-dd"")");
var inputs = new AccessExpressionContext(
    System.Globalization.CultureInfo.InvariantCulture,
    new DateTime(2024, 2, 1),
    fields: new AccessRowValues { ["ReceivedOn"] = new DateTime(2024, 1, 31) });
Console.WriteLine(due.Evaluate(inputs)); // 2024-02-29
```

Use `=[Units]/12` for a fractional value, `=[Units]\12` for the number of complete dozens and `=[Units] Mod 12` for the remaining units. In a C# string, write the integer division operator as `@"=[Units]\12"`. Integer division and `Mod` round both operands to whole numbers before dividing. A zero divisor raises `DivideByZeroException`. These operators also work inside aggregates such as `=Sum([Units] Mod 12)`.

For a group footer, supply only that group's rows. For a report footer, pass the entire dataset. Each scope reads its rows once and retains summaries.

```csharp
var rows = new[] {
    new AccessRowValues { ["Units"] = 5 },
    new AccessRowValues { ["Units"] = null },
    new AccessRowValues { ["Units"] = -2 }
};
var group = new AccessAggregateScope(new[] { "Units" }, rows);
var footer = new AccessExpressionContext(context.Culture, context.AsOf, scope: group);
var total = AccessExpression.Parse("=Sum([Units])").Evaluate(footer); // 3.0
var count = AccessExpression.Parse("=Count([Units])").Evaluate(footer); // 2
var opening = AccessExpression.Parse("=First([Units])").Evaluate(footer); // 5
var closing = AccessExpression.Parse("=Last([Units])").Evaluate(footer); // -2
var spread = AccessExpression.Parse("=StDevP([Units])").Evaluate(footer); // 3.5
```

`First` and `Last` use the supplied row order and preserve Null at either end of a group or report. `Count(*)` includes the row containing Null. An aggregate without a supplied scope fails. An explicitly empty scope returns zero counts and Null for the other summaries. Use `=Min([RecordedAt])` and `=Max([RecordedAt])` for the lowest and highest Date/Time values in Access serial order, including the time of day. Pass wall-clock values with `DateTimeKind.Unspecified`. In reports, `=Count([ItemName])` skips Null text and `=Count([InStock])` counts both Yes and No.

Use `=Sum(Abs([Actual]-[Target]))` to total absolute deviations across rows, or `=Sum(Sgn([Actual]-[Target]))` to count increases minus decreases. `Int` rounds down and `Fix` truncates toward zero, so `Int(-7/2)` returns -4 and `Fix(-7/2)` returns -3.

Use `=Sum(DateDiff("n",[Departure],[Arrival]))` to total minute boundaries crossed on completed trips. Rows with either date missing contribute Null. For Monday-based weeks, `=Max(DatePart("ww",[Arrival],2,2))` returns the highest week number using the first four-day week rule. `=Sum(Weekday([Departure],2))` adds the weekday numbers from Monday (1) through Sunday (7). Supply these expressions to `AccessAggregateScope.ForExpressions` for standalone evaluation. Report plans build the scopes from the bound fields.

Use `Var` and `StDev` for a sample, or `VarP` and `StDevP` for the whole population. All four skip Null. With one value the sample functions return Null. The population functions return zero except for possible Single rounding residuals. Like Access, these calculations can lose precision when large values are close together.

For a Yes/No field, use `=-Sum([InStock])` to count checked records and `=Sum(-[InStock]*[Units])` to total their units. Arithmetic treats Yes as -1 and No as 0. Supply Boolean values for the field so a detail expression such as `=IIf([InStock],"Ready","Missing")` can use it directly.

To total an expression, prepare all required aggregates together. The scope reads each row once. Report plans do this automatically for each group footer.

```csharp
var amount = AccessExpression.Parse("=Sum([Units]*[Price])");
var lines = new[] {
    new AccessRowValues { ["Units"] = 2, ["Price"] = 30.125m },
    new AccessRowValues { ["Units"] = 3, ["Price"] = 10.0001m }
};
var amounts = AccessAggregateScope.ForExpressions(new[] { amount }, lines);
var inputs = new AccessExpressionContext(
    System.Globalization.CultureInfo.InvariantCulture,
    new DateTime(2025, 1, 23), scope: amounts);
var invoiceTotal = amount.Evaluate(inputs); // 90.2503m
```

Use the same parsed expressions when evaluating the scope. Aggregate arguments accept checked integer, finite Single and Double, and Currency arithmetic. For example, `=Sum([Distance]*[Units])` accepts a Double measurement and an integer quantity. Supply Double values consistently for a floating-point column. Addition, subtraction and multiplication cannot mix Double and Currency. Supply Currency as decimal values with up to four fractional digits. A missing field or overflow fails the operation. Null results are skipped.

## Embed a bitmap in a form or report

Use `AccessDesign.EmbeddedImage` for an opaque raster in a new ACE 12 layout. Give the left and top positions. The size comes from the bitmap at 96 dpi, so a 48 × 48 image takes 36 × 36 points. The control owns a copy of the pixels and has no external file dependency.

```csharp
using var app = AccessDocument.Create();
var logo = OfficeIMO.Drawing.OfficeRasterImage.Load("Logo.png");
var layout = new AccessDesign("Product")
    .EmbeddedImage("Brand", logo, OfficeLength.Points(6), OfficeLength.Points(6));
var form = app.Forms.Add("ProductForm", layout);
app.Reports.Add("ProductReport", layout);

var alternate = OfficeIMO.Drawing.OfficeRasterImage.Load("Alternate.png");
form.Controls["Brand"].ReplaceImage(alternate);
app.Save("products.accdb");
```

Use an opaque replacement of the same dimensions. The report keeps the original image. To move the form image, set `form.Controls["Brand"].Bounds`. Keep the original size and ensure the new position fits in the section. Embedded controls are independent of `Resources` and require no shared resource catalog. See [bitmap coverage and limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#embedded-control-bitmaps).

## Read an embedded control image

An image control can store a bitmap directly in the form or report. Call `TryDecodeEmbeddedImage` on a designer node to obtain an independent `OfficeRasterImage`. It decodes uncompressed 4-bit and 8-bit images with full palettes and 24-bit images. Indexed images are read-only. It reads only the stored pixels and never opens a picture path. The image retains its original resolution, independent of the control bounds.

```csharp
using var database = AccessDocument.Load("catalog.accdb");
var form = database.Forms["Products"];
var photo = form.Definition!.Children
    .SelectMany(section => section.Children)
    .Single(control => control.Name == "ProductPhoto");
if (photo.TryDecodeEmbeddedImage(out var image)) {
    image!.Save("photo.png");
}
```

Unsupported or malformed pictures return `false` and retain their original property bytes. See [embedded bitmap coverage](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#embedded-control-bitmaps).

## Add or replace a shared PNG

For a new ACCDB application, set `IncludeSharedResources` when you create the database. This adds the native tables and attachment indexes needed to store images. They are left out by default. MDB does not support this option.

```csharp
using var application = AccessDocument.Create(new AccessCreateOptions { IncludeSharedResources = true });
application.Tables.Add("Items").Columns.Add("ItemId", AccessDataType.Int32);
application.Resources.AddPng("SalesLogo", File.ReadAllBytes("Logo.png"));
application.Save("branding.accdb");
```

Use `Resources.AddPng` in a loaded ACE 12 or ACE 14 database with an existing shared resource catalog. The catalog can be empty. Choose a unique name using ASCII letters, digits and underscores. OfficeIMO stores the image as `name.png`. Adding the resource leaves form and report controls unchanged.

```csharp
using var database = AccessDocument.Load("theme.accdb");
var logo = database.Resources.AddPng("SalesLogo", File.ReadAllBytes("Logo.png"));
database.Save("branding.accdb");
```

On a complete, writable ACE 12 or ACE 14 database, select the existing image resource by name or native ID. Supply the new file bytes explicitly. The operation retains the resource name, ID, attachment file name and metadata. The stored file name and URL are never used to open files.

```csharp
using var database = AccessDocument.Load("branding.accdb");
var logo = database.Resources.Single(resource => resource.Name == "SalesLogo");
logo.ReplacePng(File.ReadAllBytes("NewLogo.png"));
database.Save("updated.accdb");
```

The supported layout has one local, uncompressed PNG attachment. The bytes must fit both `MaxValueBytes` and `MaxMetadataBytes` with the 28-byte native wrapper. Replacing an image does not compact the file or erase old pages. For resource storage details see the [application support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#application-and-vba-inspection).

## Define a table data macro

In an ACE 14 application, set a BeforeChange, BeforeDelete, AfterInsert, AfterUpdate or AfterDelete definition on a local table. OfficeIMO stores the definition without running it. Access can execute it later when someone changes records with active content enabled. OfficeIMO refuses offline row edits to tables with data macros.

```csharp
using var database = AccessDocument.Load("inventory.accdb");
database.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
    AccessDataMacroStatement.If("Id", AccessComparison.LessThanOrEqual, 0,
        AccessDataMacroStatement.RaiseError(5101, "Group IDs must be positive."))
    .Else(AccessDataMacroStatement.If("Id", AccessComparison.GreaterThan, 1000,
        AccessDataMacroStatement.SetLocalVariable("BatchSize", 24))
        .Else(AccessDataMacroStatement.SetLocalVariable("BatchSize", 12))));
database.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.AfterInsert,
    AccessDataMacroStatement.SetLocalVariable("BatchName", "Incoming"),
    AccessDataMacroStatement.SetLocalVariable("Reviewed", false),
    AccessDataMacroStatement.SetLocalVariable("BatchSize", 12));
database.Save("groups.accdb");
```

To remove only the AfterInsert definition from this example, load the saved file and select the table event.

```csharp
using var edited = AccessDocument.Load("groups.accdb");
edited.Tables["Groups"].RemoveDataMacro(AccessDataMacroEvent.AfterInsert);
edited.Save("groups-with-validation.accdb");
```

The BeforeChange definition stays in place. A missing event raises `KeyNotFoundException`. OfficeIMO refuses to remove a definition it cannot interpret. Removing the last event clears the table's macro reference. Older payload bytes may remain in unused storage.

`SetLocalVariableFromField("CurrentId", "Id")` binds the variable to the local field `[Id]` in a BeforeChange or BeforeDelete definition. Use `SetLocalVariable("CurrentId", "[Id]")` to assign the literal text instead. OfficeIMO only stores the definition.

`SetLocalVariable` stores an integer, fixed-point amount, Boolean or single-line text literal. Text accepts up to 255 UTF-16 code units. Use `AccessDataMacroStatement.SetLocalVariable("Minimum", 10m)` to store `10.0000`. OfficeIMO reads this as a decimal, distinct from the integer `10` and the quoted text `"10.0000"`. Amounts must fit the Currency range with at most four fractional digits. A string such as "True" or "=Now()" remains quoted text. Read `database.DataMacros` to inspect definitions. `Event` identifies the table event and `NativePropertyName` preserves its storage key. An unrecognized key has no typed event. A null `Statements` means the statements or XML could not be qualified for editing.

For a Yes/No field, use `AccessDataMacroStatement.If("Active", AccessComparison.Equal, false, error)` with a statement such as `AccessDataMacroStatement.RaiseError(5103, "Inactive group")`. A quoted `"False"` is a Short Text value and cannot replace a Boolean.

Use `IfNull` to distinguish a missing value from an empty string. This example requires a local Short Text field named `Label`. A text comparison accepts `Equal` or `NotEqual` and a single-line literal of up to 255 characters. The writer quotes the literal and escapes embedded double quotes.

```csharp
using var database = AccessDocument.Load("inventory.accdb");
var missing = AccessDataMacroStatement.RaiseError(5102, "Supply a group label.");
database.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange,
    AccessDataMacroStatement.IfNull("Label", missing)
        .Else(AccessDataMacroStatement.If("Label", AccessComparison.Equal, "", missing)));
database.Save("required-label.accdb");
```

Use `If` with a local Byte, Int16, Int32 or AutoNumber field and an `AccessComparison` operator. The comparison uses the field on the left and the constant on the right. `RaiseError` stores an integer error number and an optional literal description. The first example describes a validation error for nonpositive IDs and different batch sizes for the two positive ranges. To inspect the definition, match each entry in `Statements` against `AccessDataMacroCondition`, `AccessDataMacroError`, `AccessDataMacroAssignment<int>`, `AccessDataMacroAssignment<decimal>`, `AccessDataMacroAssignment<bool>`, `AccessDataMacroAssignment<string>` or `AccessDataMacroComment`. Match `AccessDataMacroComparison<int>`, `AccessDataMacroComparison<decimal>`, `AccessDataMacroComparison<bool>` or `AccessDataMacroComparison<string>` to read the operator and typed literal, or `AccessDataMacroNullCheck` for a Null test. A condition exposes its true branch through `Statements` and its optional false branch through `ElseStatements`. Calling `Else` returns a new condition. Each event accepts up to eight levels of nesting and 32 statements in total, including conditions and both branches.

For a Currency field, pass a decimal literal to `If`. Use the `m` suffix even for a whole amount such as `10m`. The writer rejects amounts outside the Currency range or requiring rounding beyond four decimal places. This example stores a BeforeChange condition without running it.

```csharp
var belowMinimum = AccessDataMacroStatement.If("Cost", AccessComparison.LessThan, 12.50m,
    AccessDataMacroStatement.RaiseError(5108, "Below minimum cost"));
document.Tables["Groups"].SetDataMacro(AccessDataMacroEvent.BeforeChange, belowMinimum);
```

Use `IfFields` to compare local integer fields, including different widths. You can also compare two fields of the same Date/Time, Currency, Single or Double type. For example, `AccessDataMacroStatement.IfFields("StartAt", AccessComparison.GreaterThan, "EndAt", AccessDataMacroStatement.RaiseError(5107))` stores a date range check. These fields also support `IfNull` and `SetLocalVariableFromField`. Choose stored fields on the same table. Calculated fields are unsupported. For two Yes/No fields or two Short Text fields, choose `AccessComparison.Equal` or `AccessComparison.NotEqual`. For example, `AccessDataMacroStatement.IfFields("Active", AccessComparison.NotEqual, "Approved", AccessDataMacroStatement.RaiseError(5105))` stores a check between two Yes/No fields. Both names are checked when the event is assigned. A quoted string passed to `If` always denotes literal text. Read the second field name from `AccessDataMacroFieldComparison.OtherFieldName`.

```csharp
var invalidRange = AccessDataMacroStatement.IfFields("Minimum", AccessComparison.GreaterThan, "Maximum",
    AccessDataMacroStatement.RaiseError(5104, "Minimum exceeds maximum"));
document.Tables["Limits"].SetDataMacro(AccessDataMacroEvent.BeforeChange, invalidRange);
```

## Change captions while retaining incremental properties

Some Jet 4 forms and reports store additional designer properties in a separate `BlobDelta` stream. The `access.application.compact-captions` diagnostic identifies a classless layout with matching additional properties and no event bindings. Change an explicit host or label caption through its `Caption` property. The additional properties stay intact.

```csharp
using var application = AccessDocument.Load("objects-jet4.mdb");
application.Forms["FixtureForm"].Caption = "Orders";
application.Reports["FixtureReport"].Caption = "Orders by month";
application.Reports["FixtureReport"].Controls["Label0"].Caption = "Łódź";
application.Save("orders.mdb");
```

## Inspect a bound form

The Jet 4 designer sample includes control defaults and a combo box. Read its field binding and row source without executing the SQL. The sample supports explicit caption changes without rewriting its bindings.

```csharp
using var document = AccessDocument.Load("designer-jet4.mdb");
var form = document.Forms["BoundForm1"].Definition!;
var detail = form.Children.Single(section => section.Name == "Detail");
var choice = detail.Children.Single(control => control.Name == "GroupChoice1");
Console.WriteLine(choice.ControlSource); // GroupId
Console.WriteLine(choice.RowSource);     // SELECT Id, Label FROM Groups;
```

Use `SetLookup` on a combo box in `BoundForm2` to change the lookup while retaining its `GroupId` binding and events. Choose an Int32 or AutoNumber value field and a Short Text display field on one local table. The method writes the two-column SELECT without running it.

```csharp
using var lookup = AccessDocument.Load("designer-jet4.mdb");
var columns = lookup.Tables["Contacts"].Columns;
lookup.Forms["BoundForm2"].Controls["GroupChoice2"].SetLookup(columns["Id"], columns["DisplayName"]);
lookup.Save("contact-lookup.mdb");
```

Use `Bind` on a text box to change the field while keeping the control identity. Set `Expression` for a row calculation. In the Jet 4 sample, `BoundForm2` supports these edits. `BoundForm1` has a saved `NameMap` with separate field identities, so changing a text box source is rejected.

```csharp
using var database = AccessDocument.Load("designer-jet4.mdb");
var form = database.Forms["BoundForm2"];
form.Controls["DisplayName2"].Bind(database.Tables["Contacts"].Columns["Id"]);
database.Save("contact-id.mdb");
form.Controls["DisplayName2"].Expression = AccessExpression.Parse("=[Id]+[GroupId]");
database.Save("contact-calculation.mdb");
```

The same sample includes `document.Reports["BoundReport"]`. Inspect its `Definition` for the page sections or use `ReadPageSettings()` to read its saved A4 sheet size and margins. On these Jet 4 layouts without code-behind, events or incremental changes, set `Caption` on the report or on its `Label0` control. The form supports moving its bound combo box and resizing the Detail section. Set the bounds before reducing the section height so the controls always fit.

```csharp
var contacts = document.Forms["BoundForm1"];
contacts.Controls["GroupChoice1"].Bounds = AccessBounds.Points(8, 67.5, 154, 20.5);
contacts.Sections[AccessSection.Detail].Height = OfficeLength.Points(90);
contacts.Width = OfficeLength.Points(170);
document.Save("contacts.mdb");
```

The same compact Jet 4 form supports inert event text. Set the binding after editing the layout. On a form without a class, clear all bindings before changing its dimensions or captions again.

```csharp
using var database = AccessDocument.Load("designer-jet4.mdb");
var contacts = database.Forms["BoundForm1"];
contacts.SetEventBinding(AccessEventKind.AfterUpdate, "=Len(\"sample\")", "GroupChoice1");
database.Save("contacts-with-binding.mdb");
```

Call `ValidateDesignerEvents()` inside a `BeginUpdate()` scope to check staged bindings while you can still roll back. Each diagnostic identifies the affected designer or the document if the catalog is incomplete. You can repair a binding and check again in the same scope. Commit only when the list is empty, or dispose the scope without committing to discard the changes.

To check bindings again after changing code or macros, set `AccessSaveOptions.RequireResolvedDesignerEvents` to `true`. Pass the options to `AssessSave` for diagnostics or directly to `Save`. The check runs before writing and covers recognized events on forms, reports and their controls. Load the complete database with application decoding enabled. See [designer event checks](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#designer-event-checks) for the supported targets and limits.

Attach the class first, then call `BindProcedure` to check the native class identity, receiver and private procedure signature before storing the binding. Omit the control name for a form or report event. For example, `Private Sub Form_Open(ByRef Cancel As Integer)` and `Private Sub Form_Open(Cancel As Integer)` both match `AccessEventKind.Open`. The class must use the [supported event procedure declarations and bodies](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md#event-procedures-retained-by-layout-edits). OfficeIMO never compiles or runs the source.

For other VBA source, `SetEventBinding` accepts the raw marker `"[Event Procedure]"` when the designer has code-behind. That operation leaves declaration matching to the caller. Pass `null` instead of the marker to clear an event without removing its procedure.

```csharp
using var database = AccessDocument.Load("designer-jet4.mdb");
var form = database.Forms["BoundForm1"];
form.CodeBehind("Private Sub GroupChoice1_AfterUpdate()\r\nEnd Sub\r\n");
form.BindProcedure(AccessEventKind.AfterUpdate, "GroupChoice1");
form.Caption = "Contacts";
database.Save("contacts-with-class.mdb");
```

On compact Jet 4 desktop layouts with control defaults, use `EditLayout` to add or remove static labels in Detail or the existing report page sections. The application must have a complete reference inventory. A standard module such as the one in the designer sample blocks structural changes. Attached classes may start with `Option Compare Database` and `Option Explicit`. Each procedure must match an event binding and may contain blank lines, apostrophe comments and at most one literal assignment to its declared `Cancel`, `KeyCode`, `KeyAscii` or `Response` argument. For example, an Error handler may contain `Response = 1`. Layout edits preserve the code without running it. Labels must fit without overlapping other controls. Removing a label with an event binding is rejected.

To replace a text box with a new control identity, remove it and add its replacement in the same `EditLayout` call. For example, `form.EditLayout(l => l.RemoveControl("DisplayName2").TextBox("ContactNumber", id, AccessBounds.Points(8, 37.5, 155, 19)))` uses the local `Id` column. This requires a Detail text box, no events on the removed control and no saved `NameMap`. By default, new text boxes enter the tab order just before the first remaining combo box, or at the end if there are none. Existing inputs retain their relative order.

Use `form.GetTabOrder()` to read the stored keyboard order. To change it, list every Detail text box and combo box in the final layout exactly once. Labels stay outside the tab order. For example, `form.EditLayout(l => l.TabOrder("GroupChoice2", "ContactNumber"))` puts the combo box first while keeping the drawing order and event targets intact.

When you remove the only text box, the first combo box becomes the first input. By default, adding a new text box places it before that combo box. The combo box keeps its identity, row source and events. On a qualified form without a saved `NameMap`, `form.EditLayout(l => l.RemoveControl("GroupChoice2"))` removes the trailing combo box if it has no events. You can add several bound or calculated text boxes in one edit. Removing an earlier input shifts the remaining tab indices while preserving each retained control identity.

Use `ComboBox` inside `EditLayout` to append a lookup after existing inputs. The first field stores the selected value. The next two fields provide the key and label from a local lookup table. The form stores the lookup without executing the query.

```csharp
var contacts = document.Tables["Contacts"].Columns;
var groups = document.Tables["Groups"].Columns;
form.EditLayout(layout => layout.ComboBox("ChooseGroup", contacts["GroupId"],
    groups["Id"], groups["Label"], AccessBounds.Points(6, 66, 150, 18)));
```

Call `ComboBox` more than once to append multiple lookups in tab order. Removing a lookup closes the gap in the tab order without replacing the remaining controls. To replace an event-free combo box in one edit, call `RemoveControl` before `ComboBox` in the same callback. The new control receives a new identity. Use `SetLookup` to keep the existing identity and event bindings.

```csharp
using var database = AccessDocument.Load("contacts-with-bound-classes.mdb");
var form = database.Forms["BoundForm2"];
form.EditLayout(layout => layout.RemoveControl("DisplayName2"));
form.EditLayout(layout => layout.CalculatedTextBox(
    "NextNumber", AccessExpression.Parse("=[Id]+1"), AccessBounds.Points(6, 36, 150, 18)));
database.Forms["BoundForm1"].EditLayout(layout =>
    layout.Label("Notes", "Enter notes", AccessBounds.Points(6, 95, 150, 17.5)));
database.Save("contacts-with-notes.mdb");
```

## Edit an existing form or report

With the designer sample (ACE 14 after Access saved the embedded macro), change the heading and bind the existing text box to another local field. Saving leaves the embedded Click macro inert.

```csharp
using var document = AccessDocument.Load("designer-ace12.accdb");
var form = document.Forms["BoundForm1"];
form.Caption = "Customer directory";
form.Controls["Title1"].Caption = "Customer identifier";
form.SetClickMacro("Title1", AccessMacroAction.Beep, AccessMacroAction.StopMacro);
form.Controls["DisplayName1"].Bind(document.Tables["Contacts"].Columns["Id"]);
document.Reports["BoundReport"].Caption = "Customer summary";
document.Save("directory.accdb");
```

## Create or edit a standalone macro

Use `form.BindMacro(AccessEventKind.Click, document.Macros["Review"], "Done")` to reference a decoded standalone macro on a button. Omit the control name for a form or report event. The macro must belong to the same document. Startup macros, detached objects and opaque definitions are rejected. Use `form.SetEventBinding(AccessEventKind.Click, null, "Done")` to clear the reference. These operations never run the macro.

Jet 4 and ACE 12 support adding and replacing standalone macros. On ACE 14, use `Actions` to replace a decoded, single-stream non-startup macro. `Macros.Add` also works on a complete ACE 14 database with an existing Scripts namespace. The first macro can create a missing directory and storage folder when the namespace has qualified inherited permissions and no orphaned storage. In a populated directory, each script must have one Blob and permissions must be uniform. You can add a new macro even if none of the existing actions can be decoded. Opaque scripts remain read-only and keep their original bytes. Supply 1 to 32 ordered actions. `AccessMacro.Definition.Actions` exposes the same `AccessMacroAction` values in storage order. Saving never runs them.

```csharp
using var document = AccessDocument.Load("objects-jet4.mdb");
document.Macros.Add("StopReview", AccessMacroAction.StopMacro);
document.Macros.Add("BrowseItems",
    AccessMacroAction.Hourglass(true),
    AccessMacroAction.ShowAllRecords,
    AccessMacroAction.GoToPage(3, right: OfficeLength.Points(6), down: OfficeLength.Points(12)),
    AccessMacroAction.Hourglass(false));
document.Macros["FixtureMacro"].Actions(
    AccessMacroAction.MessageBox("Ready", "Inventory", AccessMessageIcon.Information, beep: false),
    AccessMacroAction.StopMacro);
document.Save("edited.mdb");
```

Use `document.Macros.Remove("StopReview")` to remove an unused standalone macro in a qualified application created by OfficeIMO. Clear or replace its event bindings first. For example, `form.SetEventBinding(AccessEventKind.Click, null, "Done")` clears the Click binding on a button named `Done`. Call `Save` to persist the change. Removal requires a complete reference check and leaves old allocated pages available for separate compaction.

`AccessGoToPageAction` exposes `Page`, `Right` and `Down`. The two offsets are `OfficeLength` values and remain null when omitted. `AccessHourglassAction.Enabled` records the requested cursor state. `AccessMacroAction.FindNext` and `AccessMacroAction.ShowAllRecords` take no arguments.

Use `action.Name` for the native name and `action is AccessMessageBoxAction notice` to inspect `notice.Message`, `notice.Title`, `notice.Icon` and `notice.BeepEnabled`. Message and optional title accept up to 255 UTF-16 code units each. Both must be single-line literals without a leading equals sign. An omitted title keeps the native default. Unrecognized or expression-based actions keep the macro opaque.

## Limits

File operations keep SQL, VBA, macros, and linked tables inert. The roadmap tracks an optional Access provider for DbaClientX. Reading, preservation, editing, creation and conversion are qualified separately in the [operation matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md), and the [Access design](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.access-design.md) explains the model.

## Learn more

- [OfficeIMO.Access on officeimo.com](https://officeimo.com/products/access/) and the [Access docs](https://officeimo.com/docs/access/).
- [Access guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.access-guide.md) and the [operation matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md).

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows.
- Dependencies: `OfficeIMO.Core` only.
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 0 | 2 | 0 | 0 | 0 | 0 |
| Read | 2 | 0 | 0 | 0 | 0 | 0 |
| Edit | 0 | 2 | 0 | 0 | 0 | 0 |
| Preserve | 2 | 0 | 0 | 0 | 0 | 0 |
| Inspect | 2 | 0 | 0 | 0 | 0 | 0 |
| Convert | 0 | 4 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Access` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
