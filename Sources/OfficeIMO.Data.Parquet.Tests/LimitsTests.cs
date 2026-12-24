using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class LimitsTests {
    [Fact]
    public void ChargesDictionaryExpansionAcrossRows() {
        var schema = new[] { ParquetField.Primitive("payload", ParquetType.String, false) };
        using var file = new MemoryStream();
        string value = new('x', 2048);
        ParquetFile.Write(file, Enumerable.Repeat(value, 20), schema, row => new object?[] { row });
        using var reader = ParquetFile.Open(file, new ParquetReaderOptions { MaxDecompressedBytes = 10 * 1024 });
        Assert.True(reader.Read());
        Assert.Equal(value, reader.GetString(0));
        Assert.Throws<InvalidDataException>(() => { while (reader.Read()) { } });
    }

    [Fact]
    public void ReportsTextThatIsNotUtf8AsInvalidData() {
        using var file = new MemoryStream();
        ParquetFile.Write(file, new[] { "damaged" }, new[] { ParquetField.Primitive("name", ParquetType.String, false) }, row => new object?[] { row },
            new ParquetWriterOptions { Compression = ParquetCompression.Uncompressed, DictionaryEncoding = false, DeltaEncoding = false });
        byte[] bytes = file.ToArray();
        bytes[bytes.AsSpan().IndexOf("damaged"u8)] = 0xff;
        using var reader = ParquetFile.Open(new MemoryStream(bytes));

        Assert.Throws<InvalidDataException>(() => reader.Read());
    }

    [Fact]
    public void AppliesCompatibleMetadataLimitsOnReadAndWrite() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int32, false) };
        using var file = new MemoryStream();
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => ParquetFile.Write(file, new[] { 1 }, schema,
            row => new object?[] { row }, new ParquetWriterOptions { MaxMetadataItems = 20 }));
        using var valid = new MemoryStream();
        ParquetFile.Write(valid, new[] { 1 }, schema, row => new object?[] { row },
            new ParquetWriterOptions { MaxMetadataItems = 100 });
        OfficeLimitExceededException limit = Assert.Throws<OfficeLimitExceededException>(() =>
            ParquetFile.Open(valid, new ParquetReaderOptions { MaxMetadataItems = 20 }));
        Assert.Equal("MaxMetadataItems", limit.LimitName);
        using var reader = ParquetFile.Open(valid, new ParquetReaderOptions { MaxMetadataItems = 100 });
        Assert.True(reader.Read());
        Assert.Equal(1, reader.GetInt32(0));
    }

    [Theory]
    [InlineData(ParquetCompression.Gzip)]
    [InlineData(ParquetCompression.Zstandard)]
    public void ReadsCompressedPagesAboveTheArchiveEntryDefault(ParquetCompression compression) {
        var schema = new[] { ParquetField.Primitive("payload", ParquetType.Binary, false) };
        var bytes = new byte[17 * 1024 * 1024];
        bytes[bytes.Length - 1] = 123;
        using var file = new MemoryStream();
        ParquetFile.Write(file, new[] { bytes }, schema, row => new object?[] { row },
            new ParquetWriterOptions { Compression = compression, MaxPageBytes = 20 * 1024 * 1024 });
        using var reader = ParquetFile.Open(file);
        Assert.True(reader.Read());
        Assert.Equal(bytes.Length, reader.GetBytes(0, 0, null, 0, 0));
        var last = new byte[1];
        Assert.Equal(1, reader.GetBytes(0, bytes.Length - 1, last, 0, 1));
        Assert.Equal(123, last[0]);
    }

    [Fact]
    public void ChargesKeptDictionaryTextOnceToTheColumnBuffer() {
        var schema = new[] { ParquetField.Primitive("payload", ParquetType.String, false) };
        using var file = new MemoryStream();
        string value = new('x', 2048);
        ParquetFile.Write(file, Enumerable.Repeat(value, 20), schema, row => new object?[] { row });
        using var reader = ParquetFile.OpenColumns(file, new ParquetReaderOptions { MaxBufferedBytes = 16 * 1024 });
        Assert.All(reader.ReadColumn<string>(0, 0).Values.ToArray(), text => Assert.Equal(value, text));
    }

    [Theory]
    [InlineData(ParquetType.String)]
    [InlineData(ParquetType.Binary)]
    public void ChargesExpandedColumnValuesToTheCumulativeLimit(ParquetType type) {
        var schema = new[] { ParquetField.Primitive("payload", type, false) };
        using var file = new MemoryStream();
        object value = type == ParquetType.String ? new string('x', 2048) : new byte[2048];
        ParquetFile.Write(file, Enumerable.Repeat(value, 20), schema, row => new object?[] { row });
        using var reader = ParquetFile.OpenColumns(file, new ParquetReaderOptions { MaxDecompressedBytes = 10 * 1024 });
        Assert.Throws<InvalidDataException>(() => {
            if (type == ParquetType.String) reader.ReadColumn<string>(0, 0);
            else reader.ReadColumn<byte[]>(0, 0);
        });
    }

    [Fact]
    public void CountsKeptDictionaryTextTowardTheRowGroupBuffer() {
        // 40 distinct 4 KiB strings, each on two rows: about 160 KiB of dictionary and 320 KiB of decoded text kept
        // with the row group while its rows are read.
        var schema = new[] { ParquetField.Primitive("payload", ParquetType.String, false) };
        var rows = Enumerable.Range(0, 80).Select(i => new string((char)('a' + i % 40 % 26), 4096) + (i % 40)).ToArray();
        using var file = new MemoryStream();
        ParquetFile.Write(file, rows, schema, row => new object?[] { row });
        Assert.Throws<InvalidDataException>(() => ReadAll(file, 300 * 1024));
        Assert.Equal(rows, ReadAll(file, 600 * 1024));

        static List<string> ReadAll(MemoryStream file, long limit) {
            using var reader = ParquetFile.Open(new MemoryStream(file.ToArray()), new ParquetReaderOptions { MaxBufferedBytes = limit });
            var read = new List<string>();
            while (reader.Read()) read.Add(reader.GetString(0));
            return read;
        }
    }

    [Fact]
    public void BoundsDeltaScratchByTheValuesAPageHolds() {
        // One value per page; each page then declares a 16,256-value delta block it never fills.
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64, false) };
        using var file = new MemoryStream();
        using (var writer = ParquetFile.CreateColumns(file, schema, new ParquetWriterOptions {
                   DictionaryEncoding = false, MaxPageBytes = 24, Compression = ParquetCompression.Uncompressed }))
            writer.WriteColumn(new long[2000]);
        byte[] bytes = file.ToArray();
        int pages = Patch(bytes, new byte[] { 0x80, 0x01, 0x04, 0x01, 0x00 }, (data, at) => data[at + 1] = 0x7F);
        Assert.Equal(2000, pages);

        using var reader = ParquetFile.OpenColumns(new MemoryStream(bytes));
        long before = Allocated();
        Assert.Equal(new long[2000], reader.ReadColumn<long>(0, 0).Values.ToArray());
        Assert.True(Allocated() - before < 8 * 1024 * 1024);
    }

    [Fact]
    public void RejectsMoreValuesThanRowsBeforeAllocatingTheirLevels() {
        // The page and the column chunk declare about a million values for a row group of one row.
        var schema = new[] { ParquetField.Primitive("flag", ParquetType.Boolean, false) };
        using var file = new MemoryStream();
        ParquetFile.Write(file, new bool[20_000], schema, row => new object?[] { row },
            new ParquetWriterOptions { Compression = ParquetCompression.Uncompressed });
        byte[] bytes = file.ToArray();
        // 20,000 as a zigzag varint; in file order: the page's values, the file's rows, the chunk's values, the group's rows.
        var occurrences = new List<int>();
        Patch(bytes, new byte[] { 0xC0, 0xB8, 0x02 }, (_, at) => occurrences.Add(at));
        Assert.Equal(4, occurrences.Count);
        foreach (int index in new[] { 0, 2 }) Write(bytes, occurrences[index], 0xFE, 0xFF, 0x7F);
        foreach (int index in new[] { 1, 3 }) Write(bytes, occurrences[index], 0x82, 0x80, 0x00);

        using var reader = ParquetFile.OpenColumns(new MemoryStream(bytes));
        Assert.Equal(1L, reader.RowGroupRowCounts[0]);
        long before = Allocated();
        Assert.Throws<InvalidDataException>(() => reader.ReadColumn<bool>(0, 0));
        Assert.True(Allocated() - before < 2 * 1024 * 1024);

        static void Write(byte[] data, int at, params byte[] value) => Buffer.BlockCopy(value, 0, data, at, value.Length);
    }

    // .NET Framework has no per-thread allocation count, so there the read is checked without its allocation bound.
    private static long Allocated() =>
#if NET
        GC.GetAllocatedBytesForCurrentThread();
#else
        0;
#endif

    private static int Patch(byte[] data, byte[] pattern, Action<byte[], int> patch) {
        int found = 0;
        for (int at = 0; at <= data.Length - pattern.Length; at++) {
            int matched = 0;
            while (matched < pattern.Length && data[at + matched] == pattern[matched]) matched++;
            if (matched < pattern.Length) continue;
            patch(data, at);
            found++;
            at += pattern.Length - 1;
        }
        return found;
    }
}
