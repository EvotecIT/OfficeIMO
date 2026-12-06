using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class LimitsTests {
    [Fact]
    public void ChargesDictionaryExpansionAcrossRows() {
        var schema = new[] { ParquetField.Primitive("payload", ParquetType.String, false) };
        using var file = new MemoryStream();
        string value = new('x', 2048);
        ParquetDocument.Write(file, Enumerable.Repeat(value, 20), schema, row => new object?[] { row });
        using var reader = ParquetDocument.Open(file, new ParquetReadOptions { MaxDecompressedBytes = 10 * 1024 });
        Assert.True(reader.Read());
        Assert.Equal(value, reader.GetString(0));
        Assert.Throws<InvalidDataException>(() => { while (reader.Read()) { } });
    }

    [Fact]
    public void AppliesCompatibleMetadataLimitsOnReadAndWrite() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int32, false) };
        using var file = new MemoryStream();
        Assert.Throws<InvalidOperationException>(() => ParquetDocument.Write(file, new[] { 1 }, schema,
            row => new object?[] { row }, new ParquetWriteOptions { MaxMetadataItems = 20 }));
        using var valid = new MemoryStream();
        ParquetDocument.Write(valid, new[] { 1 }, schema, row => new object?[] { row },
            new ParquetWriteOptions { MaxMetadataItems = 100 });
        Assert.Throws<InvalidDataException>(() => ParquetDocument.Open(valid, new ParquetReadOptions { MaxMetadataItems = 20 }));
        using var reader = ParquetDocument.Open(valid, new ParquetReadOptions { MaxMetadataItems = 100 });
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
        ParquetDocument.Write(file, new[] { bytes }, schema, row => new object?[] { row },
            new ParquetWriteOptions { Compression = compression, MaxPageBytes = 20 * 1024 * 1024 });
        using var reader = ParquetDocument.Open(file);
        Assert.True(reader.Read());
        Assert.Equal(bytes.Length, reader.GetBytes(0, 0, null, 0, 0));
        var last = new byte[1];
        Assert.Equal(1, reader.GetBytes(0, bytes.Length - 1, last, 0, 1));
        Assert.Equal(123, last[0]);
    }
}
