using System.Data;
using System.Data.Common;
using System.Globalization;
using System.Text;
using OfficeIMO.Data;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    // The same cells in adjacent columns and spread over all 16,384 must read the same. Cells turn up, lose their value
    // and disappear from one row to the next, so nothing may remain from the row that used the storage before.
    [Theory]
    [InlineData(150, false, true)]
    [InlineData(150, false, false)]
    [InlineData(150, true, true)]
    [InlineData(150, true, false)]
    public void WideSparseSheet_ReadsTheSameValuesAsAdjacentColumns(int rows, bool rowsOutOfOrder, bool useCachedFormulaResult) {
        string[] adjacent = { "A", "B", "C", "D", "E", "F" };
        string[] spread = { "A", "B", "C", "ZZ", "XFC", "XFD" };
        string narrow = CreateWindowedIndexWorkbook(WideSparseWorksheet(adjacent, rows, rowsOutOfOrder));
        string wide = CreateWindowedIndexWorkbook(WideSparseWorksheet(spread, rows, rowsOutOfOrder));
        var options = new ExcelReaderOptions { UseCachedFormulaResult = useCachedFormulaResult, InferSchema = true };
        try {
            int[] ordinals = { 0, 1, 2, 701, 16382, 16383 };
            using (var expected = ExcelDocument.OpenReader(narrow, options))
            using (var actual = ExcelDocument.OpenReader(wide, options)) AssertWideRows(expected, actual, ordinals, rows);

            using ExcelDocument narrowDocument = ExcelDocument.Load(narrow);
            using ExcelDocument wideDocument = ExcelDocument.Load(wide);
            using (var expected = narrowDocument.CreateDataReader(options))
            using (var actual = wideDocument.CreateDataReader(options)) AssertWideRows(expected, actual, ordinals, rows);

            // A named range has its own reader when it is narrow.
            string lastRow = (rows + 1).ToString(CultureInfo.InvariantCulture);
            using (var expected = narrowDocument.Sheets[0].CreateDataReader(RangeOptions("A1:F" + lastRow)))
            using (var actual = wideDocument.Sheets[0].CreateDataReader(RangeOptions("A1:XFD" + lastRow))) AssertWideRows(expected, actual, ordinals, rows);

            Assert.Equal(
                narrowDocument.Sheets[0].RowsAs<WideSparseRow>(options).Select(row => (row.H0, row.H3, row.H5)),
                wideDocument.Sheets[0].RowsAs<WideSparseRow>(options).Select(row => (row.H0, row.H3, row.H5)));
            Assert.Equal(
                narrowDocument.Sheets[0].EnumerateCells(options).Select(cell => (cell.Row, ordinals[cell.Column - 1] + 1, cell.Value)),
                wideDocument.Sheets[0].EnumerateCells(options).Select(cell => (cell.Row, cell.Column, cell.Value)));
        } finally {
            File.Delete(narrow);
            File.Delete(wide);
        }

        ExcelReaderOptions RangeOptions(string range) => new() { A1Range = range, UseCachedFormulaResult = useCachedFormulaResult, InferSchema = true };
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WideSparseXlsbSheet_ReadsTheSameValuesAsAdjacentColumns(bool inferSchema) {
        const int rows = 150;
        byte[] narrow = CreateXlsb(new[] { "A", "B", "C", "D", "E", "F" });
        byte[] wide = CreateXlsb(new[] { "A", "B", "C", "ZZ", "XFC", "XFD" });
        var options = new ExcelReaderOptions { InferSchema = inferSchema };
        int[] ordinals = { 0, 1, 2, 701, 16382, 16383 };
        using (var expected = ExcelDocument.OpenReader(new MemoryStream(narrow), options))
        using (var actual = ExcelDocument.OpenReader(new MemoryStream(wide), options)) AssertWideRows(expected, actual, ordinals, rows);

        using (var expected = ExcelDocument.OpenReader(new MemoryStream(narrow), options))
        using (var actual = ExcelDocument.OpenReader(new MemoryStream(wide), options)) {
            Assert.Equal(
                expected.RowsAs<WideSparseRow>().Select(row => (row.H0, row.H3, row.H5)),
                actual.RowsAs<WideSparseRow>().Select(row => (row.H0, row.H3, row.H5)));
        }

#if NET
        // Borrowed text belongs to one row, and later rows of the same column hold other kinds of cells.
        using (var expected = ExcelDocument.OpenReader(new MemoryStream(narrow), options))
        using (var actual = ExcelDocument.OpenReader(new MemoryStream(wide), options)) {
            while (expected.Read()) {
                Assert.True(actual.Read());
                for (int column = 0; column < ordinals.Length; column++) {
                    Assert.Equal(expected.TryGetUtf8Text(column, out ReadOnlySpan<byte> text), actual.TryGetUtf8Text(ordinals[column], out ReadOnlySpan<byte> wideText));
                    Assert.Equal(text.ToArray(), wideText.ToArray());
                }
            }
        }
#endif

        static byte[] CreateXlsb(string[] columns) {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            try {
                using (ExcelDocument created = ExcelDocument.Create(path)) {
                    created.AddSheet("Wide").Cell(2, 1).Value(new DateTime(2026, 1, 1)); // Style 1 is the date style of the cells below.
                    created.Save();
                }
                PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(WideSparseWorksheet(columns, rows, rowsOutOfOrder: false)));
                using ExcelDocument document = ExcelDocument.Load(path);
                using var stream = new MemoryStream();
                document.Save(stream, ExcelFileFormat.Xlsb);
                return stream.ToArray();
            } finally {
                File.Delete(path);
            }
        }
    }

    // Sheets read in order are inflated ahead on a pool thread; one thread reads each part when it is asked for.
    [Fact]
    public void WideSparseSheets_ReadTheSameInOrderWithAndWithoutReadingAhead() {
        const int sheets = 5;
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument created = ExcelDocument.Create(path)) {
                for (int sheet = 1; sheet <= sheets; sheet++) created.AddSheet("Wide" + sheet).Cell(1, 1).Value("H0");
                created.Sheets[0].Cell(2, 1).Value(new DateTime(2026, 1, 1)); // Style 1 is the date style of the cells below.
                created.Save();
            }
            for (int sheet = 1; sheet <= sheets; sheet++) {
                string xml = WideSparseWorksheet(new[] { "A", "B", "C", "ZZ", "XFC", "XFD" }, 400, rowsOutOfOrder: false, shift: sheet);
                Assert.True(xml.Length > 32 * 1024); // Smaller parts are not read ahead.
                PackageEntries.Replace(path, $"xl/worksheets/sheet{sheet}.xml", Encoding.UTF8.GetBytes(xml));
            }

            List<object?>[] ahead = ReadSheets(new ExcelReaderOptions().Execution.Mode);
            List<object?>[] alone = ReadSheets(ExcelExecutionMode.Sequential);
            for (int sheet = 0; sheet < sheets; sheet++) {
                Assert.Equal(alone[sheet], ahead[sheet]);
                // Every sheet has its own cells: kinds and numbers are shifted between sheets.
                for (int other = 0; other < sheet; other++) Assert.NotEqual(ahead[other], ahead[sheet]);
            }
        } finally {
            File.Delete(path);
        }

        List<object?>[] ReadSheets(ExcelExecutionMode mode) {
            var options = new ExcelReaderOptions { InferSchema = true };
            options.Execution.Mode = mode;
            var read = Enumerable.Range(0, sheets).Select(_ => new List<object?>()).ToArray();
            using (ExcelDocument document = ExcelDocument.Load(path)) {
                for (int sheet = 0; sheet < sheets; sheet++) {
                    foreach (ExcelCellValueInfo cell in document.Sheets[sheet].EnumerateCells(options)) read[sheet].AddRange(new[] { cell.Row, cell.Column, cell.Value });
                }
            }
            using (ExcelDocument document = ExcelDocument.Load(path)) {
                for (int sheet = 0; sheet < sheets; sheet++) {
                    using IDataReader reader = document.Sheets[sheet].CreateDataReader(options);
                    var values = new object[reader.FieldCount];
                    while (reader.Read()) {
                        reader.GetValues(values);
                        for (int column = 0; column < values.Length; column++) {
                            if (values[column] != DBNull.Value) read[sheet].AddRange(new[] { column, values[column] });
                        }
                    }
                }
            }
            return read;
        }
    }

    [Fact]
    public void WideRows_KeptValuesCountAgainstTheBufferLimit() {
        string[] columns = Enumerable.Range(1, 256).Select(column => ExcelA1.CellReference(1, column).TrimEnd('1')).ToArray();
        string path = CreateWindowedIndexWorkbook(WideSparseWorksheet(columns, 3, rowsOutOfOrder: false));
        try {
            // One row fits, and only sampling keeps more than one.
            using (var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { InferSchema = false, MaxDataReaderBufferedCells = 256 })) {
                Assert.Equal(256, reader.FieldCount);
                for (int row = 0; row < 3; row++) Assert.True(reader.Read());
                Assert.False(reader.Read());
            }
            // Rows out of order are all kept until they can be returned in order.
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(WideSparseWorksheet(columns, 3, rowsOutOfOrder: true)));
            AssertLimit(inferSchema: false);
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(WideSparseWorksheet(columns, 3, rowsOutOfOrder: false)));
            AssertLimit(inferSchema: true);
        } finally {
            File.Delete(path);
        }

        void AssertLimit(bool inferSchema) {
            var exception = Assert.Throws<OfficeLimitExceededException>(() => {
                using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { InferSchema = inferSchema, MaxDataReaderBufferedCells = 256 });
                _ = reader.FieldCount;
            });
            Assert.Equal(nameof(ExcelReaderOptions.MaxDataReaderBufferedCells), exception.LimitName);
        }
    }

    [Fact]
    public void RowsOutOfOrder_RepeatedCellsCountAgainstTheBufferLimit() {
        string repeated = string.Concat(Enumerable.Repeat("<c r=\"A3\"/>", 100));
        string path = CreateWindowedIndexWorkbook(WindowedIndexWorksheet(
            "<row r=\"1\"><c r=\"A1\"><v>1</v></c></row><row r=\"3\">" + repeated + "</row><row r=\"2\"><c r=\"A2\"><v>2</v></c></row>"
            // A narrow sheet needs a later row to be read row by row.
            + "<row r=\"4097\"><c r=\"A4097\"><v>4</v></c></row>", "A1:A4097"));
        try {
            var exception = Assert.Throws<OfficeLimitExceededException>(() => {
                using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { HasHeaderRow = false, MaxDataReaderBufferedCells = 50 });
                while (reader.Read()) { }
            });
            Assert.Equal(nameof(ExcelReaderOptions.MaxDataReaderBufferedCells), exception.LimitName);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void WideRows_GetValuesFillsAStringArray(ExcelFileFormat format) {
        string[] expected = Enumerable.Range(1, 256).Select(column => "Text " + column).ToArray();
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(new MemoryStream())) {
            ExcelSheet sheet = document.AddSheet("Wide");
            for (int column = 1; column <= expected.Length; column++) sheet.Cell(1, column).Value(expected[column - 1]);
            document.Save(stream, format);
        }
        stream.Position = 0;
        using var reader = ExcelDocument.OpenReader(stream, new ExcelReaderOptions { HasHeaderRow = false });
        Assert.True(reader.Read());
        var values = new string[expected.Length];
        Assert.Equal(expected.Length, reader.GetValues(values));
        Assert.Equal(expected, values);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WideRows_CancelingStopsTheReaderWhileSampledRowsAreLeft(bool async) {
        string path = CreateWindowedIndexWorkbook(WideSparseWorksheet(new[] { "A", "B", "IV" }, 20, rowsOutOfOrder: false));
        try {
            using var cancellation = new CancellationTokenSource();
            using ExcelDocument document = ExcelDocument.Load(path);
            using var reader = (DbDataReader)document.Sheets[0].CreateDataReader(
                new ExcelReaderOptions { A1Range = "A1:IV21", InferSchema = true, CancellationToken = cancellation.Token });
            Assert.True(reader.Read());
            cancellation.Cancel();
            if (async) await Assert.ThrowsAnyAsync<OperationCanceledException>(() => reader.ReadAsync(CancellationToken.None));
            else Assert.ThrowsAny<OperationCanceledException>(() => reader.Read());
        } finally {
            File.Delete(path);
        }
    }

    private static void AssertWideRows(IDataReader expected, IDataReader actual, int[] ordinals, int expectedRows) {
        Assert.Equal(16384, actual.FieldCount);
        for (int column = 0; column < ordinals.Length; column++) {
            Assert.Equal(expected.GetName(column), actual.GetName(ordinals[column]));
            Assert.Equal(expected.GetFieldType(column), actual.GetFieldType(ordinals[column]));
        }

        var expectedValues = new object[expected.FieldCount];
        var actualValues = new object[actual.FieldCount];
        int rows = 0;
        AssertNoCurrentRow();
        while (expected.Read()) {
            Assert.True(actual.Read());
            // Some rows are read value by value, some at once and some both ways.
            if (rows % 3 != 0) {
                for (int column = 0; column < ordinals.Length; column++) {
                    Assert.Equal(expected.IsDBNull(column), actual.IsDBNull(ordinals[column]));
                    Assert.Equal(expected.GetValue(column), actual.GetValue(ordinals[column]));
                }
            }
            if (rows % 3 != 1) {
                expected.GetValues(expectedValues);
                Assert.Equal(actualValues.Length, actual.GetValues(actualValues));
                Assert.Equal(expectedValues, ordinals.Select(ordinal => actualValues[ordinal]));
                Assert.Equal(expectedValues.Count(value => value != DBNull.Value), actualValues.Count(value => value != DBNull.Value));
            }
            rows++;
        }
        Assert.False(actual.Read());
        Assert.Equal(expectedRows, rows);
        AssertNoCurrentRow();

        void AssertNoCurrentRow() {
            foreach (IDataReader reader in new[] { expected, actual }) {
                Assert.Throws<InvalidOperationException>(() => reader.GetValue(0));
                Assert.Throws<InvalidOperationException>(() => reader.IsDBNull(0));
                Assert.Throws<InvalidOperationException>(() => reader.GetString(0));
                Assert.Throws<InvalidOperationException>(() => reader.GetValues(new object[1]));
            }
        }
    }

    private static string WideSparseWorksheet(string[] columns, int dataRows, bool rowsOutOfOrder, int shift = 0) {
        var rows = new List<string> {
            "<row r=\"1\">" + string.Concat(columns.Select((column, index) =>
                $"<c r=\"{column}1\" t=\"inlineStr\"><is><t>H{index}</t></is></c>")) + "</row>"
        };
        for (int row = 2; row <= dataRows + 1; row++) {
            var cells = new StringBuilder();
            for (int column = 0; column < columns.Length; column++) {
                string start = $"<c r=\"{columns[column]}{row}\"";
                int number = (row + shift * 1000) * 10 + column;
                cells.Append(((row + shift + column * 3) % 10) switch {
                    0 => start + $"><v>{number}</v></c>",
                    1 => start + "/>",
                    2 => start + $" t=\"inlineStr\"><is><t>Żółć &amp; {number}</t></is></c>",
                    3 => start + $"><f>{number}+1</f><v>{number + 1}</v></c>",
                    4 => start + $"><f>{number}+2</f></c>",
                    5 => start + $" t=\"str\"><v>text {number}</v></c>",
                    6 => start + " t=\"inlineStr\"/>",
                    7 => start + $" t=\"b\"><v>{number % 2}</v></c>",
                    8 => start + $" s=\"1\"><v>{number}</v></c>",
                    _ => string.Empty
                });
            }
            // A row without cells stays in the sheet.
            rows.Add(row % 17 == 0 ? $"<row r=\"{row}\"/>" : $"<row r=\"{row}\">{cells}</row>");
        }
        if (rowsOutOfOrder) rows.Reverse(rows.Count - 2, 2);
        string last = columns[columns.Length - 1] + (dataRows + 1).ToString(CultureInfo.InvariantCulture);
        return WindowedIndexWorksheet(string.Concat(rows), "A1:" + last);
    }

    private sealed class WideSparseRow {
        public object? H0 { get; set; }
        public string? H3 { get; set; }
        public string? H5 { get; set; }
    }
}
