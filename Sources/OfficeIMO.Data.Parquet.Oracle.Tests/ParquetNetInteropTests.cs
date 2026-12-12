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

    [Theory]
    [InlineData("sorted", true)]
    [InlineData("narrow-random", true)]
    [InlineData("negative", true)]
    [InlineData("extremes", true)]
    [InlineData("full-random", false)]
    public async Task IntegerColumnsUseDeltaEncodingWhenItIsSmaller(string pattern, bool expectDelta) {
        const int rows = 1003;
        var random = new Random(17);
        long[] wide = new long[rows];
        int[] narrow = new int[rows];
        for (int i = 0; i < rows; i++) {
            (narrow[i], wide[i]) = pattern switch {
                "sorted" => (i * 3, i * 3_000_000_000L),
                "narrow-random" => (random.Next(-1000, 1000), random.Next(-1000, 1000) * 1_000_000L),
                "negative" => (-i * 5, -i * 5_000_000_000L),
                // Alternating limits wrap around: each delta is plus or minus one at the physical width.
                "extremes" => i % 2 == 0 ? (int.MinValue, long.MinValue) : (int.MaxValue, long.MaxValue),
                _ => (random.Next(int.MinValue, int.MaxValue), (long)random.Next(int.MinValue, int.MaxValue) << 32 | (uint)random.Next())
            };
        }
        int?[] ints = narrow.Select((value, i) => i % 7 == 0 ? (int?)null : value).ToArray();
        long?[] longs = wide.Select((value, i) => i % 11 == 0 ? (long?)null : value).ToArray();
        var schema = new[] { ParquetField.Primitive("int32", ParquetType.Int32), ParquetField.Primitive("int64", ParquetType.Int64) };

        // Dictionaries are off so each pattern decides between delta and PLAIN, in one page and across many pages.
        foreach (int pageBytes in new[] { 16 * 1024 * 1024, 700 }) {
            using var file = new MemoryStream();
            ParquetDocument.Write(file, Enumerable.Range(0, rows), schema, i => new object?[] { ints[i], longs[i] },
                new ParquetWriteOptions { MaxPageBytes = pageBytes, DictionaryEncoding = false });

            file.Position = 0;
            using (var oracle = await global::Parquet.ParquetReader.CreateAsync(file, leaveStreamOpen: true)) {
                using var group = oracle.OpenRowGroupReader(0);
                var fields = oracle.Schema.GetDataFields();
                Assert.Equal(ints, Assert.IsType<int?[]>((await group.ReadColumnAsync(fields[0])).Data));
                Assert.Equal(longs, Assert.IsType<long?[]>((await group.ReadColumnAsync(fields[1])).Data));
                foreach (var column in oracle.Metadata!.RowGroups[0].Columns)
                    Assert.Equal(expectDelta, column.MetaData!.Encodings.Contains(global::Parquet.Meta.Encoding.DELTA_BINARY_PACKED));
            }

            file.Position = 0;
            using var reader = ParquetDocument.Open(file, new ParquetReadOptions { LeaveOpen = true });
            for (int i = 0; i < rows; i++) {
                Assert.True(reader.Read());
                Assert.Equal(ints[i], reader.IsDBNull(0) ? null : reader.GetInt32(0));
                Assert.Equal(longs[i], reader.IsDBNull(1) ? null : reader.GetInt64(1));
            }
            Assert.False(reader.Read());
        }
    }

    [Fact]
    public async Task DatesAndTimestampsStayPlainForReadersWithoutTemporalDelta() {
        var start = new DateTime(2024, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        DateTime[] days = Enumerable.Range(0, 400).Select(i => start.AddDays(i)).ToArray();
        DateTime[] stamps = Enumerable.Range(0, 400).Select(i => start.AddSeconds(i * 37.5)).ToArray();
        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, days.Length), new[] {
            ParquetField.Primitive("day", ParquetType.Date, false),
            ParquetField.Primitive("stamp", ParquetType.TimestampMicros, false, adjustedToUtc: true)
        }, i => new object?[] { days[i], stamps[i] }, new ParquetWriteOptions { DictionaryEncoding = false });

        file.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(file);
        foreach (var column in oracle.Metadata!.RowGroups[0].Columns)
            Assert.DoesNotContain(global::Parquet.Meta.Encoding.DELTA_BINARY_PACKED, column.MetaData!.Encodings);
        using var group = oracle.OpenRowGroupReader(0);
        var fields = oracle.Schema.GetDataFields();
        Assert.Equal(days, Assert.IsType<DateTime[]>((await group.ReadColumnAsync(fields[0])).Data).Select(day => day.Date));
        Assert.Equal(stamps.Select(stamp => stamp.Ticks), Assert.IsType<DateTime[]>((await group.ReadColumnAsync(fields[1])).Data).Select(stamp => stamp.Ticks));
    }

    [Fact]
    public async Task DeltaEncodingCanBeTurnedOffForPlainOnlyReaders() {
        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, 500), new[] { ParquetField.Primitive("id", ParquetType.Int32, false) },
            i => new object?[] { i }, new ParquetWriteOptions { DeltaEncoding = false, DictionaryEncoding = false });
        file.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(file);
        var encodings = oracle.Metadata!.RowGroups[0].Columns[0].MetaData!.Encodings;
        Assert.DoesNotContain(global::Parquet.Meta.Encoding.DELTA_BINARY_PACKED, encodings);
        using var group = oracle.OpenRowGroupReader(0);
        Assert.Equal(Enumerable.Range(0, 500), Assert.IsType<int[]>((await group.ReadColumnAsync(oracle.Schema.GetDataFields()[0])).Data));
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
