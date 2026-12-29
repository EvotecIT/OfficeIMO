using System.Data;
using System.Data.Common;
using System.Globalization;
using System.Text;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    // The same cells in adjacent columns and spread over all 16,384 must read the same. Cells turn up, lose their value
    // and disappear from one row to the next, so nothing may remain from the row that used the storage before.
    [Theory]
    [InlineData(150, false, true)]
    [InlineData(150, false, false)]
    [InlineData(40, true, true)] // Rows out of order are buffered whole, within the cell limit.
    [InlineData(40, true, false)]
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
    }

    // Sheets read in order are inflated ahead on a pool thread; one thread reads each part when it is asked for.
    [Fact]
    public void WideSparseSheets_ReadTheSameInOrderWithAndWithoutReadingAhead() {
        const int sheets = 5;
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument created = ExcelDocument.Create(path)) {
                for (int sheet = 1; sheet <= sheets; sheet++) created.AddSheet("Wide" + sheet).Cell(1, 1).Value("H0");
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
    public void WideRows_SampledValuesCountAgainstTheBufferLimit() {
        string[] columns = Enumerable.Range(1, 256).Select(column => ExcelA1.CellReference(1, column).TrimEnd('1')).ToArray();
        string path = CreateWindowedIndexWorkbook(WideSparseWorksheet(columns, 3, rowsOutOfOrder: false));
        try {
            // One row fits, and only sampling keeps more than one.
            using (var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { InferSchema = false, MaxDataReaderBufferedCells = 256 })) {
                Assert.Equal(256, reader.FieldCount);
                for (int row = 0; row < 3; row++) Assert.True(reader.Read());
                Assert.False(reader.Read());
            }
            var exception = Assert.Throws<OfficeLimitExceededException>(() => {
                using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { InferSchema = true, MaxDataReaderBufferedCells = 256 });
                _ = reader.FieldCount;
            });
            Assert.Equal(nameof(ExcelReaderOptions.MaxDataReaderBufferedCells), exception.LimitName);
        } finally {
            File.Delete(path);
        }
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
                cells.Append(((row + shift + column * 3) % 9) switch {
                    0 => start + $"><v>{number}</v></c>",
                    1 => start + "/>",
                    2 => start + $" t=\"inlineStr\"><is><t>Żółć &amp; {number}</t></is></c>",
                    3 => start + $"><f>{number}+1</f><v>{number + 1}</v></c>",
                    4 => start + $"><f>{number}+2</f></c>",
                    5 => start + $" t=\"str\"><v>text {number}</v></c>",
                    6 => start + " t=\"inlineStr\"/>",
                    7 => start + $" t=\"b\"><v>{number % 2}</v></c>",
                    _ => string.Empty
                });
            }
            // A row without cells stays in the sheet.
            rows.Add(row % 17 == 0 ? $"<row r=\"{row}\"/>" : $"<row r=\"{row}\">{cells}</row>");
        }
        if (rowsOutOfOrder) (rows[^1], rows[^2]) = (rows[^2], rows[^1]);
        string last = string.Create(CultureInfo.InvariantCulture, $"{columns[^1]}{dataRows + 1}");
        return WindowedIndexWorksheet(string.Concat(rows), "A1:" + last);
    }

    private sealed class WideSparseRow {
        public object? H0 { get; set; }
        public string? H3 { get; set; }
        public string? H5 { get; set; }
    }
}
