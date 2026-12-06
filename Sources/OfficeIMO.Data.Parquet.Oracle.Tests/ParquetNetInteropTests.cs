using OfficeIMO.Data.Parquet;
using Parquet;
using Parquet.Data;
using Parquet.Schema;

namespace OfficeIMO.Tests;

public sealed class ParquetNetInteropTests {
    [Theory]
    [InlineData(CompressionMethod.Snappy, ParquetCompression.Snappy)]
    [InlineData(CompressionMethod.Gzip, ParquetCompression.Gzip)]
    [InlineData(CompressionMethod.Zstd, ParquetCompression.Zstandard)]
    [InlineData(CompressionMethod.None, ParquetCompression.Uncompressed)]
    public async Task ExchangesNullableColumnsAndStatistics(CompressionMethod oracleCodec, ParquetCompression codec) {
        var ids = new DataField<int>("id", true);
        var texts = new DataField<string>("text", true);
        var schema = new ParquetSchema(ids, texts);
        int?[] numbers = Enumerable.Range(0, 257).Select(i => i % 11 == 0 ? (int?)null : i - 130).ToArray();
        string?[] labels = Enumerable.Range(0, 257).Select(i => i % 7 == 0 ? null : i % 5 == 0 ? "" : "powtórzenie").ToArray();
        using var oracleFile = new MemoryStream();
        using (var writer = await ParquetWriter.CreateAsync(schema, oracleFile)) {
            writer.CompressionMethod = oracleCodec;
            using var group = writer.CreateRowGroup();
            await group.WriteColumnAsync(new DataColumn(ids, numbers));
            await group.WriteColumnAsync(new DataColumn(texts, labels));
        }

        using (var actual = ParquetDocument.Open(oracleFile, new ParquetReadOptions { LeaveOpen = true })) {
            for (int i = 0; i < numbers.Length; i++) {
                Assert.True(actual.Read());
                Assert.Equal(numbers[i], actual.IsDBNull(0) ? (int?)null : actual.GetInt32(0));
                Assert.Equal(labels[i], actual.IsDBNull(1) ? null : actual.GetString(1));
            }
            Assert.False(actual.Read());
        }

        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, numbers.Length), new[] {
            ParquetField.Primitive("id", ParquetType.Int32),
            ParquetField.Primitive("text", ParquetType.String)
        }, i => new object?[] { numbers[i], labels[i] }, new ParquetWriteOptions { Compression = codec });
        file.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(file);
        using var readGroup = oracle.OpenRowGroupReader(0);
        var fields = oracle.Schema.GetDataFields();
        Assert.Equal(numbers, Assert.IsType<int?[]>((await readGroup.ReadColumnAsync(fields[0])).Data));
        Assert.Equal(labels, Assert.IsType<string[]>((await readGroup.ReadColumnAsync(fields[1])).Data));
        var statistics = readGroup.GetStatistics(fields[0]);
        Assert.NotNull(statistics);
        Assert.Equal(numbers.Count(n => n == null), statistics.NullCount);
        Assert.Equal(numbers.Min(), statistics.MinValue);
        Assert.Equal(numbers.Max(), statistics.MaxValue);
    }

    [Fact]
    public async Task OracleReadsLevelsAndIndicesThatMixRepeatsWithChangingValues() {
        // Blocks alternate between long repeats (null runs, one repeated label) and short-lived values,
        // with block lengths that do not line up with groups of eight.
        string?[] labels = Enumerable.Range(0, 1000).Select(i => (i % 61) switch {
            < 12 => null,
            < 31 => "steady",
            _ => "value " + (i % 5)
        }).ToArray();
        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, labels.Length), new[] { ParquetField.Primitive("text", ParquetType.String) },
            i => new object?[] { labels[i] });
        file.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(file);
        using var readGroup = oracle.OpenRowGroupReader(0);
        Assert.Equal(labels, Assert.IsType<string[]>((await readGroup.ReadColumnAsync(oracle.Schema.GetDataFields()[0])).Data));
    }
}
