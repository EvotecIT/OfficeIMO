# OfficeIMO.Reader.Access

Read a local MDB or ACCDB through [OfficeIMO.Reader](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.reader.md).
The adapter uses the [native Access engine](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/SUPPORT.md) and needs no installed database provider.

## Choose what to read

```csharp
using OfficeIMO.Reader;
using OfficeIMO.Reader.Access;

var inventory = new OfficeDocumentReaderBuilder().AddAccessHandler().Build();
var objects = inventory.ReadDocument("customers.accdb");

var data = new OfficeDocumentReaderBuilder().AddAccessHandler(new ReaderAccessOptions {
    TableNames = new[] { "Customers" },
    MaxRows = 5000,
    MaxCharacters = 1000000
}).Build();
var result = data.ReadDocument("customers.accdb", new ReaderOptions {
    ComputeHashes = true,
    MaxTableRows = 100
});
foreach (var chunk in result.Chunks)
    foreach (var table in chunk.Tables ?? Array.Empty<ReaderTable>())
        Console.WriteLine($"{table.Title}  {table.Rows.Count} rows");
```

The default inventory includes object names, kinds and availability. Set `ObjectNames` to restrict the inventory.
Selecting only `TableNames` returns the requested local tables without inventory entries. Combine both lists to get both projections.
The adapter never follows links, runs queries or invokes macros or VBA.

`MaxTableRows` controls the rows per chunk up to 1,000. The default total limits are 10,000 rows and 4,194,304 characters across the selection.
Exceeding a limit fails the read. Each table chunk carries its table name and starting row offset. Empty tables retain their column names.
Check diagnostics for absent or unavailable selections and chunk warnings for nulls represented as empty text and omitted binary, complex or opaque payloads.
Use the typed [Access API](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Access/README.md) to preserve native values.
