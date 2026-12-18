using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class ColumnWriterTests {
    private static readonly ParquetField[] Schema = {
        ParquetField.Primitive("id", ParquetType.Int64, false),
        ParquetField.Primitive("count", ParquetType.Int32),
        ParquetField.Primitive("score", ParquetType.Double),
        ParquetField.Primitive("flag", ParquetType.Boolean),
        ParquetField.Primitive("label", ParquetType.String),
        ParquetField.Primitive("day", ParquetType.Date),
        ParquetField.Primitive("price", ParquetType.Decimal, precision: 18, scale: 2),
        ParquetField.Primitive("small", ParquetType.Int16),
        ParquetField.Primitive("when", ParquetType.TimestampMicros, adjustedToUtc: true),
        ParquetField.Primitive("blob", ParquetType.Binary)
    };

    private static object?[] Row(int i) => new object?[] {
        (long)i * 7 - 300, i % 5 == 0 ? null : i - 50, i % 4 == 0 ? null : i * 1.5, i % 6 == 0 ? null : i % 2 == 0,
        i % 9 == 0 ? null : i % 2 == 0 ? "label " + (i % 4) : "note " + i, i % 8 == 0 ? null : new DateTime(2000, 1, 1).AddDays(i),
        i % 10 == 0 ? null : i / 100m, (short)(i % 300 - 150),
        i % 7 == 0 ? null : new DateTime(2024, 3, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(i * 37),
        i % 3 == 0 ? null : new[] { (byte)i, (byte)(i >> 8) }
    };

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WritesTheSameFileAsTheRowWriterAndCopiesReadColumns(bool useDictionary) {
        var options = new ParquetWriterOptions { RowsPerGroup = 300, DictionaryEncoding = useDictionary };
        using var rowFile = new MemoryStream();
        Assert.Equal(717, ParquetFile.Write(rowFile, Enumerable.Range(0, 717), Schema, Row, options).ItemsWritten);

        using var columnFile = new MemoryStream();
        using (var writer = ParquetFile.CreateColumns(columnFile, Schema, options)) {
            int start = 0;
            foreach (int count in new[] { 300, 300, 117 }) {
                var rows = Enumerable.Range(start, count).Select(Row).ToArray();
                Write<long>(writer, rows, 0);
                Write<int>(writer, rows, 1);
                Write<double>(writer, rows, 2);
                Write<bool>(writer, rows, 3);
                Write<string>(writer, rows, 4);
                Write<DateTime>(writer, rows, 5);
                Write<decimal>(writer, rows, 6);
                Write<short>(writer, rows, 7);
                Write<DateTime>(writer, rows, 8);
                Write<byte[]>(writer, rows, 9);
                start += count;
            }
            Assert.Equal(3, writer.RowGroupCount);
            Assert.Equal(717, writer.Complete().ItemsWritten);
        }
        Assert.Equal(rowFile.ToArray(), columnFile.ToArray());

        // Columns read back as typed arrays write the same file again.
        columnFile.Position = 0;
        using var copy = new MemoryStream();
        using (var source = ParquetFile.OpenColumns(columnFile, new ParquetReaderOptions { LeaveOpen = true }))
        using (var writer = ParquetFile.CreateColumns(copy, source.Schema, options)) {
            for (int g = 0; g < source.RowGroupCount; g++) {
                writer.WriteColumn(source.ReadColumn<long>(g, 0));
                writer.WriteColumn(source.ReadColumn<int>(g, 1));
                writer.WriteColumn(source.ReadColumn<double>(g, 2));
                writer.WriteColumn(source.ReadColumn<bool>(g, 3));
                writer.WriteColumn(source.ReadColumn<string>(g, 4));
                writer.WriteColumn(source.ReadColumn<DateTime>(g, 5));
                writer.WriteColumn(source.ReadColumn<decimal>(g, 6));
                writer.WriteColumn(source.ReadColumn<short>(g, 7));
                writer.WriteColumn(source.ReadColumn<DateTime>(g, 8));
                writer.WriteColumn(source.ReadColumn<byte[]>(g, 9));
            }
        }
        Assert.Equal(columnFile.ToArray(), copy.ToArray());
    }

    [Fact]
    public void RejectsColumnsThatDoNotFitTheSchemaOrTheGroup() {
        var schema = new[] {
            ParquetField.Primitive("id", ParquetType.Int64, false),
            ParquetField.Primitive("count", ParquetType.Int32),
            ParquetField.List("tags", ParquetField.Primitive("element", ParquetType.String))
        };
        using var file = new MemoryStream();
        using (var writer = ParquetFile.CreateColumns(file, schema)) {
            Assert.Throws<InvalidCastException>(() => writer.WriteColumn(new[] { 1, 2, 3 }));
            Assert.Throws<ArgumentException>(() => writer.WriteColumn(new[] { 1L, 2L, 3L }, new[] { true, false, true }));
            writer.WriteColumn(new[] { 1L, 2L, 3L });
            Assert.Throws<ArgumentException>(() => writer.WriteColumn(new[] { 1, 2 }));
            writer.WriteColumn(new[] { 1, 2, 3 }, new[] { true, false, true });
            Assert.Throws<NotSupportedException>(() => writer.WriteColumn(new[] { "a", "b", "c" }));
            Assert.Equal(2, writer.NextColumn);
        }
        // The last group was left unfinished, so no footer was written.
        Assert.True(file.Length > 4);
        file.Position = 0;
        Assert.ThrowsAny<Exception>(() => ParquetFile.Open(file));
    }

    [Fact]
    public void ClosesRowGroupsAtTheBufferedSize() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64, false), ParquetField.Primitive("label", ParquetType.String, false) };
        object?[] Item(int i) => new object?[] { (long)i, "row " + i };
        const int rows = 50_000;

        using var defaults = new MemoryStream();
        ParquetFile.Write(defaults, Enumerable.Range(0, rows), schema, Item);
        defaults.Position = 0;
        using (var reader = ParquetFile.OpenColumns(defaults))
            Assert.Equal(new long[] { rows }, reader.RowGroupRowCounts);

        using var sized = new MemoryStream();
        ParquetFile.Write(sized, Enumerable.Range(0, rows), schema, Item, new ParquetWriterOptions { RowGroupBytes = 128 * 1024 });
        sized.Position = 0;
        using var columns = ParquetFile.OpenColumns(sized);
        long[] counts = columns.RowGroupRowCounts.ToArray();
        Assert.True(counts.Length > 1);
        Assert.Equal(rows, counts.Sum());
        // A value counts its PLAIN size plus one level slot: 8 + 1 for the id, 4 + text + 1 for the label.
        // Each closed group is the first row count whose values reach the configured size.
        long row = 0;
        for (int g = 0; g < counts.Length; g++) {
            var ids = columns.ReadColumn<long>(g, 0).Values.ToArray();
            var labels = columns.ReadColumn<string>(g, 1).Values.ToArray();
            Assert.Equal(Enumerable.Range((int)row, ids.Length).Select(i => (long)i), ids!);
            long bytes = labels.Sum(label => 14L + label!.Length);
            if (g < counts.Length - 1) {
                Assert.True(bytes >= 128 * 1024, $"Group {g} closed at {bytes} bytes.");
                Assert.True(bytes - 14 - labels[labels.Length - 1]!.Length < 128 * 1024, $"Group {g} closed one row late.");
            }
            row += ids.Length;
        }
    }

    private static void Write<T>(ParquetColumnWriter writer, object?[][] rows, int ordinal) {
        var values = new T[rows.Length];
        var validity = new bool[rows.Length];
        for (int i = 0; i < rows.Length; i++) {
            if (rows[i][ordinal] is not T value) continue;
            values[i] = value;
            validity[i] = true;
        }
        writer.WriteColumn(values, validity);
    }
}
