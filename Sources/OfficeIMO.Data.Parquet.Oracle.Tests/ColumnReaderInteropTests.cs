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
            Assert.Equal(groups[g].Ids, columns.ReadColumn<long>(g, "id").Values);
            Assert.Equal(groups[g].Counts, Nullable(columns.ReadColumn<int>(g, "count")));
            Assert.Equal(groups[g].Scores, Nullable(columns.ReadColumn<double>(g, "score")));
            Assert.Equal(groups[g].Flags, columns.ReadColumn<bool>(g, "flag").Values);
            var text = columns.ReadColumn<string>(g, "label");
            Assert.Equal(groups[g].Labels, text.Values.Select((value, i) => text.IsNull(i) ? null : value));
        }
    }

    private static T?[] Nullable<T>(ParquetColumn<T> column) where T : struct =>
        column.Values.Select((value, i) => column.IsNull(i) ? (T?)null : value).ToArray();
}
