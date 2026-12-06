using System.Numerics;
using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class LogicalTypesTests {
    [Fact]
    public void PreservesNativeAndExactLogicalValues() {
        var utc = new DateTime(1965, 6, 3, 10, 0, 0, DateTimeKind.Utc).AddTicks(1234560);
        var time = TimeSpan.FromTicks(12345670);
        var id = Guid.Parse("b19efa1c-7f57-4f4b-8519-bd9962ef85ba");
        var largeDecimal = new ParquetDecimal(BigInteger.Pow(10, 35) + 77, 12);
        var columns = new (ParquetField Field, object Value)[] {
            (ParquetField.Primitive("bool", ParquetType.Boolean), true),
            (ParquetField.Primitive("int8", ParquetType.Int8), (sbyte)-123),
            (ParquetField.Primitive("int16", ParquetType.Int16), (short)-32000),
            (ParquetField.Primitive("int64", ParquetType.Int64), long.MinValue),
            (ParquetField.Primitive("uint8", ParquetType.UInt8), byte.MaxValue),
            (ParquetField.Primitive("uint16", ParquetType.UInt16), ushort.MaxValue),
            (ParquetField.Primitive("uint32", ParquetType.UInt32), uint.MaxValue),
            (ParquetField.Primitive("single", ParquetType.Single), -123.25f),
            (ParquetField.Primitive("double", ParquetType.Double), double.PositiveInfinity),
            (ParquetField.Primitive("decimal", ParquetType.Decimal, precision: 20, scale: 4), -1234.125m),
            (ParquetField.Primitive("wide", ParquetType.Decimal, precision: 38, scale: 12), largeDecimal),
            (ParquetField.Primitive("date", ParquetType.Date), new DateTime(1900, 1, 1)),
            (ParquetField.Primitive("time_ms", ParquetType.TimeMillis), TimeSpan.FromMilliseconds(42)),
            (ParquetField.Primitive("time_us", ParquetType.TimeMicros), time),
            (ParquetField.Primitive("time_ns", ParquetType.TimeNanos), 123456789L),
            (ParquetField.Primitive("stamp_ms", ParquetType.TimestampMillis), new DateTime(2012, 1, 2, 4, 5, 6, 7)),
            (ParquetField.Primitive("stamp_us", ParquetType.TimestampMicros, adjustedToUtc: true), utc),
            (ParquetField.Primitive("stamp_ns", ParquetType.TimestampNanos, adjustedToUtc: true), long.MinValue),
            (ParquetField.Primitive("wide_stamp_ns", ParquetType.TimestampNanos, length: 12), -(BigInteger.One << 89) - 5),
            (ParquetField.Primitive("uuid", ParquetType.Uuid), id),
            (ParquetField.Primitive("binary", ParquetType.Binary), new byte[] { 0, 255, 0 }),
            (ParquetField.Primitive("fixed", ParquetType.FixedBinary, length: 3), new byte[] { 214, 0, 0 })
        };
        using var file = new MemoryStream();
        ParquetDocument.Write(file, new[] { columns }, columns.Select(item => item.Field).ToArray(),
            items => items.Select(item => item.Value).ToArray());
        using var reader = ParquetDocument.Open(file);
        Assert.True(reader.Read());
        for (int i = 0; i < columns.Length; i++) {
            object value = reader.GetValue(i);
            Assert.Equal(reader.GetFieldType(i), value.GetType());
            if (columns[i].Value is ParquetDecimal exact) {
                var large = Assert.IsType<ParquetDecimal>(value);
                Assert.Equal(exact.UnscaledValue, large.UnscaledValue);
                Assert.Equal(exact.Scale, large.Scale);
            } else if (columns[i].Value is byte[] bytes) {
                Assert.Equal(bytes, Assert.IsType<byte[]>(value));
            } else if (columns[i].Value is DateTime date) {
                Assert.Equal(date, reader.GetDateTime(i));
                Assert.Equal(date.Kind, reader.GetDateTime(i).Kind);
            } else {
                Assert.Equal(columns[i].Value, value);
            }
        }
        Assert.False(reader.Read());
    }
}
