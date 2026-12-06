using System.Data;
using OfficeIMO.Data;
using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class ParquetTests {
    [Theory]
    [InlineData(ParquetCompression.Uncompressed)]
    [InlineData(ParquetCompression.Snappy)]
    [InlineData(ParquetCompression.Gzip)]
    [InlineData(ParquetCompression.Zstandard)]
    public void ReadsProjectedRowsAndNestedValuesAcrossRowGroups(ParquetCompression codec) {
        var schema = new[] {
            ParquetField.Primitive("id", ParquetType.UInt64, false),
            ParquetField.Struct("record", new[] {
                ParquetField.List("items", ParquetField.Primitive("item", ParquetType.Int32)),
                ParquetField.Map("attributes", ParquetField.Primitive("key", ParquetType.String),
                    ParquetField.Primitive("value", ParquetType.String))
            }),
            ParquetField.Primitive("label", ParquetType.String)
        };
        var first = new Dictionary<string, object?> { ["items"] = new int?[] { null, 2, null }, ["attributes"] = null };
        var third = new Dictionary<string, object?> {
            ["items"] = Array.Empty<int>(),
            ["attributes"] = new[] { new KeyValuePair<object, object?>("é", null), new KeyValuePair<object, object?>("b", "") }
        };
        var rows = new[] { new object?[] { 1UL, first, "repeat" }, new object?[] { 2UL, null, null },
            new object?[] { ulong.MaxValue, third, "" } };
        using var buffer = new MemoryStream();
        ParquetDocument.Write(buffer, rows, schema, row => row, new ParquetWriteOptions { RowsPerGroup = 2, Compression = codec });
        using var reader = ParquetDocument.Open(buffer, new ParquetReadOptions { Columns = new[] { "record", "id" }, RowGroups = new[] { 1, 0 } });
        Assert.Equal(3, reader.FileRowCount);
        Assert.Equal(new long[] { 2, 1 }, reader.RowGroupRowCounts);
        Assert.True(reader.Read());
        Assert.Equal(ulong.MaxValue, reader.GetFieldValue<ulong>(1));
        var record = reader.GetFieldValue<IReadOnlyDictionary<string, object?>>(0);
        Assert.Empty(Assert.IsAssignableFrom<IReadOnlyList<object?>>(record["items"]));
        var pairs = Assert.IsAssignableFrom<IReadOnlyList<KeyValuePair<object, object?>>>(record["attributes"]);
        Assert.Null(pairs[0].Value);
        Assert.Equal("", pairs[1].Value);
        Assert.True(reader.Read());
        record = reader.GetFieldValue<IReadOnlyDictionary<string, object?>>(0);
        Assert.Equal(new object?[] { null, 2, null }, Assert.IsAssignableFrom<IReadOnlyList<object?>>(record["items"]));
        Assert.Null(record["attributes"]);
        Assert.True(reader.Read());
        Assert.True(reader.IsDBNull(0));
        Assert.False(reader.Read());
    }

    [Fact]
    public void StreamsAnAdoReaderAndMapsRowsThroughCore() {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name", typeof(string));
        table.Rows.Add(42, "Słownik");
        using var data = table.CreateDataReader();
        using var file = new MemoryStream();
        ParquetDocument.Write(file, data);
        using var reader = ParquetDocument.Open(file);
        var mapped = Assert.Single(reader.RowsAs<Model>(mapper => mapper
            .FromColumn<int>("Id", (m, id) => { m.Id = id; return m; })
            .FromColumn<string>("Name", (m, name) => { m.Name = name; return m; })));
        Assert.Equal(42, mapped.Id);
        Assert.Equal("Słownik", mapped.Name);
    }

    [Fact]
    public void PageAndExpansionLimitsFailBeforeReadingRows() {
        using var file = new MemoryStream();
        ParquetDocument.Write(file, new[] { new string('x', 8192) }, new[] { ParquetField.Primitive("text", ParquetType.String) },
            value => new object?[] { value });
        using (var limit = ParquetDocument.Open(file, new ParquetReadOptions { MaxPageBytes = 1024, LeaveOpen = true }))
            Assert.Throws<InvalidDataException>(() => limit.Read());
        using (var limit = ParquetDocument.Open(file, new ParquetReadOptions { MaxDecompressedBytes = 1024, LeaveOpen = true }))
            Assert.Throws<InvalidDataException>(() => limit.Read());
        using var reader = ParquetDocument.Open(file);
        Assert.Throws<OperationCanceledException>(() => reader.Read(new CancellationToken(true)));
        Assert.True(reader.Read());
        Assert.Equal(8192, reader.GetString(0).Length);
    }

    public sealed class Model {
        public int Id { get; set; }
        public string? Name { get; set; }
    }
}
