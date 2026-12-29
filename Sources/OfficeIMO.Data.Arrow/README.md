# OfficeIMO.Data.Arrow

`OfficeIMO.Data.Arrow` converts any forward-only `DbDataReader`—including readers from
`OfficeIMO.Excel` and `OfficeIMO.Csv`—into bounded Apache Arrow record batches, and reads record batches back as a
`DbDataReader` that the Excel and CSV writers accept.

```powershell
dotnet add package OfficeIMO.Data.Arrow
```

```csharp
using Apache.Arrow;
using OfficeIMO.Data.Arrow;
using OfficeIMO.Excel;
using System.Data.Common;

using DbDataReader reader = ExcelDocument.OpenReader(
    "report.xlsx",
    new ExcelReaderOptions { InferSchema = true });

await foreach (RecordBatch batch in reader.ReadArrowBatchesAsync(
    new ArrowReaderOptions { BatchSize = 65_536 },
    cancellationToken)) {
    using (batch) {
        // Send the batch to an analytics, IPC, or columnar processing pipeline.
    }
}
```

`ReadArrowBatches` is the synchronous form. The adapter does not accumulate the complete input in an Arrow table. Batch size and supported
fallback behavior are controlled through `ArrowReaderOptions`; the source reader retains ownership
of its own buffering and memory policy. Native adapters cover Boolean,
integer, floating-point, decimal, timestamp, `DateOnly`, `TimeOnly`, `Guid`, binary, and text
columns. Unsupported CLR types are converted to invariant text by default; set
`ConvertUnsupportedTypesToString` to `false` when the pipeline should reject them instead.
Decimal values must be exactly representable at `ArrowReaderOptions.DecimalScale`; conversion
fails instead of silently rounding an inexact value. Increase the scale when the source contains
more significant fractional digits.
Redundant fractional zeros do not cause rejection: `1.2300m` is accepted at scale 2.
The absolute scaled coefficient must also fit `DecimalPrecision`; precision 5 and scale 2
accept `999.99m` and reject `1000m`. Batch size bounds rows, not bytes; variable-size values
and the source reader's buffering still determine memory use.
When the source schema is already known, set `ArrowReaderOptions.ColumnTypes` in ordinal order and
leave reader-side inference disabled. The adapter snapshots and validates the explicit types before
reading, so the conversion does not pay a schema-sampling pass.
Set `ArrowReaderOptions.ColumnNullability` in the same ordinal order when a consumer
requires non-nullable fields. A `false` entry declares a required field; conversion
throws before returning a batch if that column contains nulls. A `true` entry permits
nulls, and omitting the option keeps all fields nullable. These settings are copied
and their width is validated before the adapter reads any rows.
CLR `DateTime` columns become timezone-less Arrow timestamps so spreadsheet and database
wall-clock values retain their original meaning. `DateTimeOffset` columns become UTC-aware
timestamps and preserve their instant. Temporal columns use nanoseconds by default so CLR
100-nanosecond precision is retained. Set `ArrowReaderOptions.TemporalUnit` to
`TimeUnit.Microsecond` when the wider microsecond timestamp range is required and accepting
sub-microsecond precision loss is appropriate.

## Record batches to XLSX

`OpenDataReader` reads Arrow record batches as one `DbDataReader`. Pass it to the workbook writer of
[OfficeIMO.Excel](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Excel/README.md)
to write the rows batch by batch, without a `DataTable`:

```csharp
using System.Data.Common;
using Apache.Arrow;
using Apache.Arrow.Ipc;
using OfficeIMO.Data.Arrow;
using OfficeIMO.Excel;

using var source = new ArrowStreamReader(File.OpenRead("sales.arrows"));

using (ExcelWorkbookWriter workbook = ExcelDocument.CreateWriter("sales.xlsx"))
using (DbDataReader rows = Batches(source).OpenDataReader(source.Schema)) {
    workbook.WriteTable("Sales", rows);
}

static IEnumerable<RecordBatch> Batches(ArrowStreamReader source) {
    while (source.ReadNextRecordBatch() is { } batch) {
        using (batch) yield return batch;
    }
}
```

The same reader works with the CSV writer, `SqlBulkCopy` and other ADO.NET consumers.

- **Ownership**: the batches stay yours. The reader has finished with one when it asks for the next,
  so an iterator like the one above disposes each batch in time and only one is in memory.
- **Schema**: every batch must have the column names, order and types of the schema you pass. A batch
  that differs throws `InvalidDataException`, and a workbook written to a file is not published. Without
  any batches, the sheet has the headers only.
- **Unsupported columns**: lists, structs, maps, unions, intervals, run-end encoded columns and
  extension types other than Arrow's UUID throw `NotSupportedException` from `OpenDataReader`, before a batch is
  requested. The message names all of them. Dictionary-encoded columns are read as their values.
- **Too many rows**: a sheet holds 1,048,576 rows, headers included. More rows fail the write and
  leave an existing file as it was. To use several sheets, call `WriteTable` once for each group of batches.

| Arrow | CLR | In the XLSX cell |
| --- | --- | --- |
| Null, in any column | `DBNull` | Blank cell |
| Text, empty text | `string` | Text, empty text |
| Boolean | `bool` | Boolean |
| Integers, floating point | The matching type; half precision as `float` | Number. Integers with more than 15 significant digits are exact text, because Excel would round them. |
| Decimals (32 to 256 bits) | `decimal` | Number, or exact text above 15 significant digits. A value that `decimal` can't hold exactly throws `InvalidDataException`. |
| Date | `DateOnly` | Date |
| Timestamp without a time zone, any unit | `DateTime` | Date and time, to the millisecond |
| Timestamp with a time zone, any unit | `DateTimeOffset` in UTC | ISO 8601 text, or a date with `ExcelWriterOptions.DateTimeOffsetWriteMode` |
| Time, duration, any unit | `TimeOnly`, `TimeSpan` | Time, to the millisecond |
| Binary | `byte[]` | Base64 text |
| UUID | `Guid` | Text |

## Managed and C streams

For consumers that expect Apache Arrow's stream contract, open a managed
`IArrowArrayStream`. It keeps the same bounded-batch behavior and leaves the source reader
caller-owned:

```csharp
using Apache.Arrow.Ipc;
using OfficeIMO.Data.Arrow;

using IArrowArrayStream stream = reader.OpenArrowStream(
    new ArrowReaderOptions { BatchSize = 16_384 });

while (await stream.ReadNextRecordBatchAsync(cancellationToken) is { } batch) {
    using (batch) {
        // Consume one bounded batch.
    }
}
```

Native engines can consume the same pipeline through the Arrow C Data Interface:

```csharp
using ArrowCArrayStreamOwner stream = reader.ExportArrowCStream(
    new ArrowReaderOptions { BatchSize = 16_384 });

using ArrowCArrayStreamOwner.ArrowCArrayStreamLease lease = stream.AcquireLease();
nint address = lease.Address;
// Pass address to a native ArrowArrayStream consumer while lease remains alive.
```

`ArrowCArrayStreamOwner` owns both the unmanaged stream struct and its managed callbacks.
The lease pins that allocation even if the owner is disposed concurrently. Native code may
invoke the stream's release callback, but it must not free the struct allocation. Dispose the
lease after the complete native call sequence. A stream owner grants one native lease only;
disposing the lease consumes the owner because the callback table may already have been released.
For managed importer round trips, use `stream.ImportArrayStream()` so callback ownership moves
exactly once without exposing an address. A second import or lease acquisition is rejected. Pass a
cancellation token to `ExportArrowCStream` when native callbacks must be cancellable; the Arrow
C ABI itself has no per-call cancellation argument. Each `get_next` call produces at most the
configured batch size; the full worksheet or CSV is never collected into one `RecordBatch`.

The CSV NativeAOT smoke consumes the C buffers directly and checks integer values, UTF-8
offsets/data, null bitmaps, signed decimal coefficients, batch boundaries and release callbacks.
This covers its declared primitive profile; it does not establish every native engine or a
portable peak-memory budget.

## Targets and dependencies

- OfficeIMO dependencies: `OfficeIMO.Core`.
- External dependencies: `Apache.Arrow`. The Excel and CSV packages do not depend on this one, so they stay free of Arrow.
- License: MIT.
