using OfficeIMO.Data.Parquet;
using Parquet;
using Parquet.Data;
using Parquet.Schema;

namespace OfficeIMO.Tests;

public sealed class ColumnReaderInteropTests {
    [Theory]
    [InlineData(CompressionMethod.Snappy)]
    [InlineData(CompressionMethod.None)]
    public async Task ReadsIndependentlyWrittenColumnsIntoTypedArrays(CompressionMethod codec) {
        var ids = new DataField<long>("id");
        var counts = new DataField<int?>("count");
        var scores = new DataField<double?>("score");
        var flags = new DataField<bool>("flag");
        var labels = new DataField<string>("label", true);
        var schema = new ParquetSchema(ids, counts, scores, flags, labels);
        var groups = new List<(long[] Ids, int?[] Counts, double?[] Scores, bool[] Flags, string?[] Labels)>();
        using var file = new MemoryStream();
        using (var writer = await global::Parquet.ParquetWriter.CreateAsync(schema, file)) {
            writer.CompressionMethod = codec;
            for (int g = 0; g < 3; g++) {
                int rows = 700 + g * 113;
                var group = (Enumerable.Range(0, rows).Select(i => (long)g * 10_000 + i * 3).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 6 == 0 ? (int?)null : i - 400).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 5 == 0 ? (double?)null : i / 8.0).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 3 == 1).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 4 == 0 ? null : i % 2 == 0 ? "repeated" : "row " + i).ToArray());
                groups.Add(group);
                using var rowGroup = writer.CreateRowGroup();
                await rowGroup.WriteColumnAsync(new DataColumn(ids, group.Item1));
                await rowGroup.WriteColumnAsync(new DataColumn(counts, group.Item2));
                await rowGroup.WriteColumnAsync(new DataColumn(scores, group.Item3));
                await rowGroup.WriteColumnAsync(new DataColumn(flags, group.Item4));
                await rowGroup.WriteColumnAsync(new DataColumn(labels, group.Item5));
            }
        }

        file.Position = 0;
        using var columns = ParquetDocument.OpenColumns(file);
        Assert.Equal(groups.Count, columns.RowGroupCount);
        for (int g = 0; g < groups.Count; g++) {
            Assert.Equal(groups[g].Ids, columns.ReadColumn<long>(g, "id").Values.ToArray());
            Assert.Equal(groups[g].Counts, Nullable(columns.ReadColumn<int>(g, "count")));
            Assert.Equal(groups[g].Scores, Nullable(columns.ReadColumn<double>(g, "score")));
            Assert.Equal(groups[g].Flags, columns.ReadColumn<bool>(g, "flag").Values.ToArray());
            var text = columns.ReadColumn<string>(g, "label");
            Assert.Equal(groups[g].Labels, text.Values.ToArray().Select((value, i) => text.IsNull(i) ? null : value));
        }
    }

    [Theory]
    [InlineData(ParquetCompression.Snappy, true)]
    [InlineData(ParquetCompression.Uncompressed, false)]
    public async Task IndependentReaderReadsColumnsWrittenFromTypedArrays(ParquetCompression codec, bool useDictionary) {
        var schema = new[] {
            ParquetField.Primitive("id", ParquetType.Int64, false), ParquetField.Primitive("count", ParquetType.Int32),
            ParquetField.Primitive("score", ParquetType.Double), ParquetField.Primitive("flag", ParquetType.Boolean, false),
            ParquetField.Primitive("label", ParquetType.String), ParquetField.Primitive("when", ParquetType.TimestampMicros, adjustedToUtc: true)
        };
        var groups = new List<(long[] Ids, int?[] Counts, double?[] Scores, bool[] Flags, string?[] Labels, DateTime?[] Times)>();
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema, new ParquetWriteOptions { Compression = codec, DictionaryEncoding = useDictionary })) {
            for (int g = 0; g < 3; g++) {
                int rows = 900 + g * 211;
                var group = (Enumerable.Range(0, rows).Select(i => (long)g * 10_000 + i * 3).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 6 == 0 ? (int?)null : i % 40 - 20).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 5 == 0 ? (double?)null : i / 8.0).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 3 == 1).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 4 == 0 ? null : i % 2 == 0 ? "repeated" : "row " + i).ToArray(),
                    Enumerable.Range(0, rows).Select(i => i % 7 == 0 ? (DateTime?)null
                        : new DateTime(2024, 3, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(i * 37)).ToArray());
                groups.Add(group);
                writer.WriteColumn(group.Item1);
                WriteNullable(writer, group.Item2);
                WriteNullable(writer, group.Item3);
                writer.WriteColumn(group.Item4);
                writer.WriteColumn(group.Item5);
                WriteNullable(writer, group.Item6);
            }
        }

        file.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(file);
        Assert.Equal(groups.Count, oracle.RowGroupCount);
        var fields = oracle.Schema.GetDataFields();
        for (int g = 0; g < groups.Count; g++) {
            using var group = oracle.OpenRowGroupReader(g);
            Assert.Equal(groups[g].Ids, (await group.ReadColumnAsync(fields[0])).Data);
            Assert.Equal(groups[g].Counts, (await group.ReadColumnAsync(fields[1])).Data);
            Assert.Equal(groups[g].Scores, (await group.ReadColumnAsync(fields[2])).Data);
            Assert.Equal(groups[g].Flags, (await group.ReadColumnAsync(fields[3])).Data);
            Assert.Equal(groups[g].Labels, (await group.ReadColumnAsync(fields[4])).Data);
            Assert.Equal(groups[g].Times, ((DateTime?[])(await group.ReadColumnAsync(fields[5])).Data)
                .Select(value => value?.ToUniversalTime()));
        }
    }

    [Fact]
    public async Task IndependentReaderReadsAChunkWhosePagesMixDeltaAndPlain() {
        // A large early jump makes the first small pages cheaper as PLAIN, while later pages stay delta-encoded.
        var values = new long?[3000];
        values[1] = 1L << 60;
        for (int i = 3; i < values.Length; i++) values[i] = i % 17 == 0 ? null : i;
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64) };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema,
                   new ParquetWriteOptions { DictionaryEncoding = false, MaxPageBytes = 96, Compression = ParquetCompression.Uncompressed }))
            WriteNullable(writer, values);

        file.Position = 0;
        using var oracle = await global::Parquet.ParquetReader.CreateAsync(file);
        using var group = oracle.OpenRowGroupReader(0);
        Assert.Equal(values, (await group.ReadColumnAsync(oracle.Schema.GetDataFields()[0])).Data);
    }

    private static void WriteNullable<T>(ParquetColumnWriter writer, T?[] values) where T : struct =>
        writer.WriteColumn(values.Select(value => value.GetValueOrDefault()).ToArray(), values.Select(value => value.HasValue).ToArray());

    private static T?[] Nullable<T>(ParquetColumn<T> column) where T : struct =>
        column.Values.ToArray().Select((value, i) => column.IsNull(i) ? (T?)null : value).ToArray();
}
