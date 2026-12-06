using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class WriterLimitsTests {
    public static TheoryData<long[], int> DeltaPagesOverThePageLimit() {
        // A large jump early in the chunk makes a few-value page's padded delta miniblock larger than its PLAIN values,
        // while the whole chunk is still far smaller delta-encoded.
        var jump = new long[1002];
        jump[1] = 1L << 60;
        for (int i = 3; i < jump.Length; i++) jump[i] = i - 3;
        var extreme = new long[1000];
        extreme[2] = long.MaxValue;
        var alternating = new long[10_000];
        for (int i = 0; i < 128; i += 2) alternating[i + 1] = 1L << 62;
        return new TheoryData<long[], int> { { jump, 64 }, { extreme, 40 }, { alternating, 700 } };
    }

    [Theory]
    [MemberData(nameof(DeltaPagesOverThePageLimit))]
    public void WritesAPagePlainWhenItsDeltaEncodingWouldPassThePageLimit(long[] values, int maxPageBytes) {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64, false) };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema,
                   new ParquetWriteOptions { UseDictionary = false, MaxPageBytes = maxPageBytes, Compression = ParquetCompression.Uncompressed }))
            writer.WriteColumn(values);

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(values, reader.ReadColumn<long>(0, 0).Values);
    }

    [Fact]
    public void WritesNarrowIntegersByTheirOwnElementType() {
        var schema = new[] {
            ParquetField.Primitive("u8", ParquetType.UInt8), ParquetField.Primitive("u16", ParquetType.UInt16),
            ParquetField.Primitive("i8", ParquetType.Int8), ParquetField.Primitive("i16", ParquetType.Int16)
        };
        byte[] u8 = { 255, 0, 128 };
        ushort[] u16 = { 65535, 0, 32768 };
        sbyte[] i8 = { -1, sbyte.MinValue, sbyte.MaxValue };
        short[] i16 = { -1, short.MinValue, short.MaxValue };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema)) {
            writer.WriteColumn(u8);
            writer.WriteColumn(u16);
            writer.WriteColumn(i8);
            writer.WriteColumn(i16);
        }

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(u8, reader.ReadColumn<byte>(0, 0).Values);
        Assert.Equal(u16, reader.ReadColumn<ushort>(0, 1).Values);
        Assert.Equal(i8, reader.ReadColumn<sbyte>(0, 2).Values);
        Assert.Equal(i16, reader.ReadColumn<short>(0, 3).Values);
    }

    [Fact]
    public void RejectsAColumnLongerThanTheRowGroupBeforeWritingIt() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int32, false) };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema, new ParquetWriteOptions { RowsPerGroup = 10 })) {
            Assert.Throws<ArgumentException>(() => writer.WriteColumn(Enumerable.Range(0, 11).ToArray()));
            writer.WriteColumn(Enumerable.Range(0, 10).ToArray());
        }

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file, new ParquetReadOptions { MaxRowsPerGroup = 10 });
        Assert.Equal(Enumerable.Range(0, 10), reader.ReadColumn<int>(0, 0).Values);
    }

    [Fact]
    public void StartsTheNextRowGroupWithARowThatWouldPassTheBufferLimit() {
        var schema = new[] { ParquetField.Primitive("blob", ParquetType.Binary, false) };
        var options = new ParquetWriteOptions { MaxBufferedBytes = 100, RowGroupBytes = 100 };
        var rows = new[] { new byte[55], Enumerable.Repeat((byte)7, 55).ToArray() };
        using var file = new MemoryStream();
        ParquetDocument.Write(file, rows, schema, row => new object?[] { row }, options);

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(2, reader.RowGroupCount);
        Assert.Equal(rows[0], reader.ReadColumn<byte[]>(0, 0).Values[0]);
        Assert.Equal(rows[1], reader.ReadColumn<byte[]>(1, 0).Values[0]);

        Assert.Throws<InvalidOperationException>(() => ParquetDocument.Write(new MemoryStream(), new[] { new byte[150] }, schema,
            row => new object?[] { row }, options));
    }

    [Fact]
    public void WritesANullableColumnWhoseFirstRowGroupHasOnlyNulls() {
        var schema = new[] { ParquetField.Primitive("count", ParquetType.Int32) };
        int?[] rows = { null, null, 5, 6 };
        using var file = new MemoryStream();
        ParquetDocument.Write(file, rows, schema, row => new object?[] { row }, new ParquetWriteOptions { RowsPerGroup = 2 });

        file.Position = 0;
        using var reader = ParquetDocument.Open(file);
        var read = new List<int?>();
        while (reader.Read()) read.Add(reader.IsDBNull(0) ? null : reader.GetInt32(0));
        Assert.Equal(rows, read);
    }

    [Fact]
    public void ChecksTheBufferLimitWhileConvertingAColumn() {
        var schema = new[] { ParquetField.Primitive("label", ParquetType.String, false) };
        using var file = new MemoryStream();
        using var writer = ParquetDocument.CreateColumns(file, schema, new ParquetWriteOptions { MaxBufferedBytes = 64 * 1024 });
        Assert.Throws<InvalidOperationException>(() => writer.WriteColumn(Enumerable.Repeat(new string('x', 1024), 100).ToArray()));
        // Nothing was written, so the file can still take a column that fits.
        writer.WriteColumn(new[] { "fits" });
    }

    [Fact]
    public void StopsWritingAColumnWhenItsOwnTokenIsCancelled() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64, false) };
        using var cancellation = new CancellationTokenSource();
        using var file = new CancellingStream(cancellation);
        using var writer = ParquetDocument.CreateColumns(file, schema);
        file.Armed = true;
        Assert.Throws<OperationCanceledException>(() =>
            writer.WriteColumn(Enumerable.Range(0, 1000).Select(i => (long)i * 31).ToArray(), null, cancellation.Token));
    }

    // Cancels its source on the first write once armed, as a caller would while a write is under way.
    private sealed class CancellingStream(CancellationTokenSource cancellation) : MemoryStream {
        internal bool Armed { get; set; }

        public override void Write(byte[] buffer, int offset, int count) {
            if (Armed) cancellation.Cancel();
            base.Write(buffer, offset, count);
        }
    }
}
