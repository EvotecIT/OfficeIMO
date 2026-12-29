# Parquet support

| Feature | Read | Write |
| --- | --- | --- |
| File and row groups | Footer, key/value metadata, schema, column projection, row-group selection, rows or whole typed columns per row group | Footer, row groups closed by row count or uncompressed size, rows or whole typed columns per row group, column chunk min/max and null count |
| Pages | Data page v1 and v2, dictionary pages, page CRC when present | Data page v1 and optional dictionary pages |
| Plain | PLAIN | PLAIN |
| Levels and dictionary | RLE/bit-packed hybrid, legacy BIT_PACKED levels, RLE_DICTIONARY, PLAIN_DICTIONARY | RLE/bit-packed hybrid levels and RLE_DICTIONARY indices; when a dictionary fills its page, the rest of the chunk is written PLAIN |
| Delta | DELTA_BINARY_PACKED, DELTA_LENGTH_BYTE_ARRAY, DELTA_BYTE_ARRAY | DELTA_BINARY_PACKED for INT32 and INT64 columns when smaller than PLAIN (`DeltaEncoding`) |
| Byte stream split | INT32, INT64, FLOAT, DOUBLE and FIXED_LEN_BYTE_ARRAY | |
| Compression | UNCOMPRESSED, SNAPPY, GZIP, ZSTD, LZ4_RAW | UNCOMPRESSED, SNAPPY, GZIP, ZSTD |
| Scalars | Boolean, signed and unsigned 8/16/32/64-bit integers, single, double, UTF-8 string and variable/fixed binary | Same |
| Logical values | Decimal, date, time and timestamp at millis/micros/nanos precision, UUID | Same |
| Nested values | Struct, LIST, MAP and repeated fields | Struct, LIST, MAP and repeated fields with an explicit schema |

Struct values use `IReadOnlyDictionary<string, object?>`. LIST values use
`IReadOnlyList<object?>` and MAP values preserve entry order as
`IReadOnlyList<KeyValuePair<object, object?>>`. For writing, pass a sequence for
a LIST and a sequence of object key/value pairs for a MAP. Null and empty
containers are distinct when the schema allows nulls.

Dates and millisecond/microsecond timestamps use `DateTime`; UTC timestamps set
`DateTimeKind.Utc`. Millisecond/microsecond times use `TimeSpan`. Nanosecond
values use exact `long` counts. Set `TemporalAsInteger` to read dates, times and
timestamps as their stored `int` or `long` values, including dates outside
.NET’s temporal range. The writer also accepts the corresponding stored
integer type for an explicit temporal field. Timestamps with a 12-byte
carrier use exact `BigInteger` counts. Decimals with precision up to 28 use
`decimal`. Larger declarations use `ParquetDecimal` with a
`BigInteger` coefficient and scale; `GetDecimal` returns those that fit a
`decimal`, and `WideDecimalAsDecimal` makes the reader report and return them as
`decimal`, as bulk copy needs. A schema inferred from a query takes the precision
and scale the query reports when the precision is 1 to 38 and the scale isn't larger
than it, and 57 digits with 28 decimals otherwise.
UUID uses `Guid`. Deprecated INT96 is
read as a UTC `DateTime` at .NET tick precision; a schema taken from such a file
writes it as an INT64 UTC microsecond timestamp.

A column holds one type. A query column whose values have several types, which
SQLite allows, is refused with an error that names it: use `CAST` in the query,
or pass a schema whose type can hold every value.

The writer never delta-encodes dates, times, timestamps and decimals, even when
delta encoding would be smaller, because some widely used readers reject those
types when they are delta-encoded. They are written PLAIN or, when it is
smaller, dictionary-encoded. Keep it that way unless those readers change.
Integer columns are delta-encoded when that is smaller than PLAIN; a page whose
delta encoding would be larger, or over `MaxPageBytes`, is written PLAIN.

The reader buffers one selected row group and applies default limits to the
footer bytes and metadata items, row-group count, rows per group, compressed/uncompressed page size,
buffered data and cumulative decompressed bytes. `MaxBufferedBytes` is a
safety limit against malformed or hostile files, not a cache size: the reader
counts decoded values at their .NET size, and the 1 GiB default fits row groups
of 64 to 128 MB uncompressed. Raise it for larger row groups from trusted sources. The row writer buffers one row group and
closes it at 1,000,000 rows or 64 MiB of uncompressed values, and retains
metadata for the footer. Its `MaxBufferedBytes` is a safety limit too: a row,
nested or not,
that would take the group past it starts the next group with the values it was
already converted to, so the source row is read once, and only a row that
does not fit on its own is rejected. The column writer checks each column
against the same limit while converting it, and a row group against
`RowsPerGroup`, so files it writes stay readable with the default reader limits. The writer also enforces footer byte and metadata item limits. For especially wide or large values,
set the row-group size and limits explicitly. Statistics omit NaNs from
min/max and omit byte-array bounds above 4 KiB.

Brotli, LZO, deprecated Hadoop LZ4 framing, encryption, external column
chunks, page-index filtering and Bloom filters are unsupported. Indexes and
Bloom filters are unnecessary for sequential decoding.
