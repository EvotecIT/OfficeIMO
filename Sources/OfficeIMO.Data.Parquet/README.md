# OfficeIMO.Data.Parquet

Read and write Apache Parquet with a forward-only ADO.NET reader. Select
columns and row groups before decoding, or send an existing `DbDataReader`
directly to the writer. Compression runs in managed code through OfficeIMO.

```sh
dotnet add package OfficeIMO.Data.Parquet
```

## Read a file

```csharp
using OfficeIMO.Data.Parquet;

using var reader = ParquetFile.Open("sales.parquet", new ParquetReaderOptions
{
    Columns = new[] { "customer", "amount" },
    RowGroups = new[] { 0 }
});

while (reader.Read())
{
    Console.WriteLine($"{reader["customer"]}: {reader["amount"]}");
}
```

Use Core's `RowsAs<T>(mapper => ...)` for typed row mapping. The reader
also exposes schema, file metadata and row counts. A seekable input stream is
required and stays open after the reader is disposed unless `ParquetReaderOptions.LeaveOpen` is false.

## Read whole columns

```csharp
using var columns = ParquetFile.OpenColumns("sales.parquet", new ParquetReaderOptions
{
    Columns = new[] { "customer", "amount" }
});

double total = 0;
for (int group = 0; group < columns.RowGroupCount; group++)
{
    ParquetColumn<double> amounts = columns.ReadColumn<double>(group, "amount");
    ReadOnlySpan<double> values = amounts.Values.Span;
    for (int row = 0; row < amounts.Count; row++)
    {
        if (!amounts.IsNull(row)) total += values[row];
    }
}
```

`ReadColumn<T>` decodes one column of one row group into an array with one
entry per row, plus a validity array for optional columns. `T` is the type
`GetFieldType` reports. Numbers, Booleans and text are copied from the decoded
pages without boxing. Repeated and nested columns are read with
`ParquetFile.Open`.

## Write a file

```csharp
using var destination = File.Create("sales.parquet");
ParquetFile.Write(destination, sourceReader, options: new ParquetWriterOptions
{
    Compression = ParquetCompression.Snappy
});
```

The writer reads from the source's next row, leaves both streams and readers
open, and writes the footer on completion. Give it an empty destination and
discard partial output if writing fails. Use the overload taking an
`IEnumerable<T>`, schema and row projection for explicitly typed or nested rows.
Numbers, Booleans and text from a source reader's typed getters are buffered
without boxing.

A row group closes at 1,000,000 rows (`RowsPerGroup`) or when its values reach
64 MiB uncompressed (`RowGroupBytes`), whichever comes first. Large groups keep
files small and make column and projected reads cheaper.

## Write whole columns

```csharp
var schema = new[]
{
    ParquetField.Primitive("customer", ParquetType.String),
    ParquetField.Primitive("amount", ParquetType.Double)
};

using var columns = ParquetFile.CreateColumns("sales.parquet", schema);
columns.WriteColumn(new[] { "Contoso", "Fabrikam", null });
columns.WriteColumn(new[] { 120.5, 0, 75.25 }, validity: new[] { true, false, true });
```

Each call writes the next column of the current row group, in schema order,
and the group is written when its last column arrives. Columns take the types
`ReadColumn<T>` returns, so a `ParquetColumn<T>` can be written back as is.
Values are encoded from the arrays without boxing. `Complete()` writes the
footer and returns the report with the row count; disposing an uncompleted
writer writes it too, but a row group left unfinished leaves the file without
one. `ParquetFile.Write` returns the same report. Nested
columns are written with the row overloads.

Use `ExcelDocument.OpenReader` or `CsvDocument.OpenReader` to supply rows.
To export a Parquet reader, use `ExcelWorkbookWriter.WriteTable` or
`CsvRowWriter.WriteDataReader`. These tabular formats work with scalar columns.
Supply an explicit schema when a source exposes columns as `object`.

See the [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Data.Parquet/SUPPORT.md) for value representations, limits and
format compatibility.
