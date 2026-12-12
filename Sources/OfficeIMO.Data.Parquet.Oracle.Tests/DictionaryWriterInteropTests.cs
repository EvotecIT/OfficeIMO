using OfficeIMO.Data.Parquet;
using Parquet;
using Parquet.Data;
using Parquet.Meta;

namespace OfficeIMO.Tests;

public sealed class DictionaryWriterInteropTests {
    // 300,000 values over 100,000 distinct entries: more entries than a 16-bit index holds, yet the bit-packed
    // indices and dictionary together take less than the PLAIN size, so the writer must choose the dictionary.
    [Theory]
    [InlineData(ParquetType.Double)]
    [InlineData(ParquetType.String)]
    public async Task WritesLargeDictionariesWhenSmallerAndAnIndependentReaderReadsThem(ParquetType type) {
        const int rows = 300_000;
        var random = new Random(17);
        int[] keys = Enumerable.Range(0, rows).Select(_ => random.Next(0, 100_000)).ToArray();
        object?[] values = keys.Select((key, i) => i % 11 == 0 ? null : type == ParquetType.Double ? key * 0.25 : (object)("entry " + key)).ToArray();
        var schema = new[] { ParquetField.Primitive("value", type) };

        byte[] Write(bool dictionary) {
            using var stream = new MemoryStream();
            ParquetDocument.Write(stream, Enumerable.Range(0, rows), schema, i => new[] { values[i] },
                new ParquetWriteOptions { DictionaryEncoding = dictionary, Compression = ParquetCompression.Uncompressed });
            return stream.ToArray();
        }
        byte[] encoded = Write(dictionary: true);
        Assert.True(encoded.Length < Write(dictionary: false).Length);

        using var reader = await global::Parquet.ParquetReader.CreateAsync(new MemoryStream(encoded, false));
        var read = new List<object?>();
        for (int g = 0; g < reader.RowGroupCount; g++) {
            ColumnChunk chunk = reader.Metadata!.RowGroups[g].Columns[0];
            Assert.Contains(Encoding.RLE_DICTIONARY, chunk.MetaData!.Encodings);
            using var group = reader.OpenRowGroupReader(g);
            DataColumn column = await group.ReadColumnAsync(reader.Schema.DataFields[0]);
            foreach (object? value in column.Data) read.Add(value);
        }
        Assert.Equal(values, read);
    }

    // Ten repeated entries, then distinct ones until the dictionary outgrows its page: the repeated part keeps its
    // indices and the rest of the chunk is written PLAIN, and both readers see every value.
    [Fact]
    public async Task KeepsTheDictionaryForTheValuesBeforeItFillsItsPage() {
        const int rows = 6000;
        string?[] values = Enumerable.Range(0, rows)
            .Select(i => i % 13 == 0 ? null : i < 3000 ? "repeated value " + (i % 10) : "distinct value " + i + new string('x', 40)).ToArray();
        var schema = new[] { ParquetField.Primitive("value", ParquetType.String) };
        byte[] Write(bool dictionary) {
            using var stream = new MemoryStream();
            ParquetDocument.Write(stream, Enumerable.Range(0, rows), schema, i => new object?[] { values[i] },
                new ParquetWriteOptions { DictionaryEncoding = dictionary, MaxPageBytes = 16 * 1024, Compression = ParquetCompression.Uncompressed });
            return stream.ToArray();
        }
        byte[] encoded = Write(dictionary: true);
        Assert.True(encoded.Length < Write(dictionary: false).Length);

        using (var ours = ParquetDocument.Open(new MemoryStream(encoded, false))) {
            int row = 0;
            while (ours.Read()) Assert.Equal(values[row++], ours.IsDBNull(0) ? null : ours.GetString(0));
            Assert.Equal(rows, row);
        }
        using var reader = await global::Parquet.ParquetReader.CreateAsync(new MemoryStream(encoded, false));
        var read = new List<object?>();
        for (int g = 0; g < reader.RowGroupCount; g++) {
            using var group = reader.OpenRowGroupReader(g);
            foreach (object? value in (await group.ReadColumnAsync(reader.Schema.DataFields[0])).Data) read.Add(value);
        }
        Assert.Equal(values, read);
    }
}
