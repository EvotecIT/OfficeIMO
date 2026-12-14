using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class ColumnReaderTests {
    private static readonly ParquetField[] Schema = {
        ParquetField.Primitive("id", ParquetType.Int64, false),
        ParquetField.Primitive("count", ParquetType.Int32),
        ParquetField.Primitive("ratio", ParquetType.Single),
        ParquetField.Primitive("score", ParquetType.Double),
        ParquetField.Primitive("flag", ParquetType.Boolean),
        ParquetField.Primitive("label", ParquetType.String),
        ParquetField.Primitive("note", ParquetType.String),
        ParquetField.Primitive("day", ParquetType.Date),
        ParquetField.Primitive("price", ParquetType.Decimal, precision: 18, scale: 2),
        ParquetField.Primitive("blob", ParquetType.Binary)
    };

    private static object?[] Row(int i) => new object?[] {
        (long)i * 7 - 300, i % 5 == 0 ? null : i - 50, i % 3 == 0 ? null : i / 4f, i % 4 == 0 ? null : i * 1.5,
        i % 6 == 0 ? null : i % 2 == 0, i % 9 == 0 ? null : "label " + (i % 4), i % 2 == 0 ? null : "note " + i,
        i % 8 == 0 ? null : new DateTime(2000, 1, 1).AddDays(i), i % 10 == 0 ? null : i / 100m, i % 7 == 0 ? null : new[] { (byte)i, (byte)(i >> 8) }
    };

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReadsEachSelectedColumnOfEachSelectedGroupAsTheRowReaderDoes(bool useDictionary) {
        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, 1000), Schema, Row,
            new ParquetWriteOptions { RowsPerGroup = 300, DictionaryEncoding = useDictionary });
        // Columns and groups are selected out of file order.
        var options = new ParquetReadOptions { Columns = new[] { "note", "id", "price", "flag", "count", "blob", "day", "label", "score", "ratio" },
            RowGroups = new[] { 3, 0, 2 }, LeaveOpen = true };

        file.Position = 0;
        var expected = new List<object[]>();
        using (var rows = ParquetDocument.Open(file, options)) {
            while (rows.Read()) {
                var values = new object[rows.FieldCount];
                rows.GetValues(values);
                expected.Add(values);
            }
        }

        file.Position = 0;
        using var columns = ParquetDocument.OpenColumns(file, options);
        Assert.Equal(new long[] { 100, 300, 300 }, columns.RowGroupRowCounts);
        var actual = expected.Select(row => new object[row.Length]).ToList();
        int start = 0;
        for (int group = 0; group < columns.RowGroupCount; group++) {
            Copy(columns.ReadColumn<string>(group, "note"), actual, start, 0);
            Copy(columns.ReadColumn<long>(group, 1), actual, start, 1);
            Copy(columns.ReadColumn<decimal>(group, 2), actual, start, 2);
            Copy(columns.ReadColumn<bool>(group, 3), actual, start, 3);
            Copy(columns.ReadColumn<int>(group, 4), actual, start, 4);
            Copy(columns.ReadColumn<byte[]>(group, 5), actual, start, 5);
            Copy(columns.ReadColumn<DateTime>(group, 6), actual, start, 6);
            Copy(columns.ReadColumn<string>(group, 7), actual, start, 7);
            Copy(columns.ReadColumn<double>(group, 8), actual, start, 8);
            Copy(columns.ReadColumn<float>(group, 9), actual, start, 9);
            start += (int)columns.RowGroupRowCounts[group];
        }
        Assert.Equal(expected.Count, start);
        Assert.Equal(expected, actual);
    }

    [Fact]
    public void RequiredColumnsHaveNoValidity() {
        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, 50), Schema, Row, new ParquetWriteOptions { DictionaryEncoding = false });
        file.Position = 0;
        using var columns = ParquetDocument.OpenColumns(file);
        var ids = columns.ReadColumn<long>(0, "id");
        Assert.Null(ids.Validity);
        Assert.Equal(Enumerable.Range(0, 50).Select(i => (long)i * 7 - 300), ids.Values.ToArray());
        var counts = columns.ReadColumn<int>(0, "count");
        Assert.True(counts.IsNull(0));
        Assert.Equal(-49, counts.Values.Span[1]);
    }

    [Fact]
    public void RejectsNestedColumnsAndMismatchedTypes() {
        using var file = new MemoryStream();
        ParquetDocument.Write(file, Enumerable.Range(0, 3), new[] {
            ParquetField.Primitive("id", ParquetType.Int32, false),
            ParquetField.List("tags", ParquetField.Primitive("element", ParquetType.String))
        }, i => new object?[] { i, new[] { "a", "b" } });
        file.Position = 0;
        using var columns = ParquetDocument.OpenColumns(file);
        Assert.Throws<NotSupportedException>(() => columns.ReadColumn<IReadOnlyList<object>>(0, "tags"));
        Assert.Throws<InvalidCastException>(() => columns.ReadColumn<long>(0, "id"));
        Assert.Throws<ArgumentOutOfRangeException>(() => columns.ReadColumn<int>(1, "id"));
    }

    private static void Copy<T>(ParquetColumn<T> column, List<object[]> rows, int start, int ordinal) {
        for (int i = 0; i < column.Count; i++)
            rows[start + i][ordinal] = column.IsNull(i) ? DBNull.Value : column.Values.Span[i]!;
    }
}
