using System.Data;
using System.IO.Compression;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Excel.Xlsb.Biff12;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLargeWorkbookLimitTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void XlsbKeepsMoreThanAHundredThousandRows(bool fromTable) {
        const int Rows = 150_000;
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        if (fromTable) {
            var table = new DataTable();
            table.Columns.Add("Number", typeof(double));
            for (int row = 2; row <= Rows; row++) table.Rows.Add((double)row);
            sheet.InsertDataTable(table);
        } else {
            sheet.SetValues(Enumerable.Range(1, Rows).Select(row => (row, 1, (object)(double)row)));
            // Formatting needs the general writer.
            sheet.Cell(1, 1).Bold();
        }

        var save = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        // A new workbook is streamed; saving it to a file also reads the result back.
        byte[] streamed = document.ToBytes(save);
        Assert.Equal(fromTable, document.LastSaveDiagnostics.Writer == ExcelSavePackageWriter.NativeBinaryDirectPackage);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsb");
        try {
            document.Save(path);
            Assert.Equal(fromTable, document.LastSaveDiagnostics.Writer == ExcelSavePackageWriter.NativeBinaryDirectPackage);
            using ExcelDocument saved = ExcelDocument.Load(path);
            Assert.True(saved.Sheets[0].TryGetCellText(Rows, 1, out string? text));
            Assert.Equal("150000", text);
        } finally {
            File.Delete(path);
        }

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(streamed));
        Assert.True(reopened.Sheets[0].TryGetCellText(Rows, 1, out string? last));
        Assert.Equal("150000", last);

        // An edited workbook is written by changing the loaded package.
        reopened.Sheets[0].Cell(1, 1).Value(7d);
        using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(reopened.ToBytes(save)));
        Assert.True(edited.Sheets[0].TryGetCellText(1, 1, out string? first));
        Assert.Equal("7", first);
        Assert.True(edited.Sheets[0].TryGetCellText(Rows, 1, out last));
        Assert.Equal("150000", last);
    }

    [Fact]
    public void AddingANoteKeepsADrawingWithThousandsOfNotes() {
        const int Notes = 25_000;
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.AddImportedComments(Enumerable.Range(1, Notes).Select(row => (row, 1, "Note", "Reviewer")).ToList(), default);

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        reopened.Sheets[0].AddComment(1, 2, "Another", "Reviewer");

        using var archive = new ZipArchive(new MemoryStream(reopened.ToBytes()));
        ZipArchiveEntry drawing = Assert.Single(archive.Entries, entry => entry.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase));
        Assert.True(drawing.Length > 12_000_000, $"The drawing has only {drawing.Length} bytes.");
        using var text = new StreamReader(drawing.Open());
        Assert.Equal(Notes + 1, text.ReadToEnd().Split(new[] { "ObjectType=\"Note\"" }, StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void PivotReadsMoreThanAMillionSourceCells() {
        const int Rows = 260_000;
        string[] headers = { "A", "B", "C", "D", "Amount" };
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        var table = new DataTable();
        foreach (string header in headers) table.Columns.Add(header, typeof(double));
        for (int row = 1; row < Rows; row++) table.Rows.Add((double)(row % 2), (double)(row % 3), (double)(row % 5), (double)(row % 7), 1d);
        sheet.InsertDataTable(table);

        ExcelPivotTable pivot = sheet.AddPivotTable("A1:E" + Rows, "H2", new ExcelPivotTableOptions {
            RowFields = headers.Take(4).ToArray(),
            DataFields = new[] { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum, "Total") }
        });

        Assert.NotNull(pivot);
    }

    [Fact]
    public void AggregatesReuseARangeWithoutChangingTheirResults() {
        const int Rows = 1_500;
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        var values = new double[Rows + 1];
        for (int row = 1; row <= Rows; row++) {
            values[row] = 0.1 * (row * 7919 % 1009) - 40;
            sheet.Cell(row, 1).Value(values[row]);
            sheet.Cell(row, 2).Formula($"A{row}*2");
            // Every other running total ends further up, so ends do not only grow.
            int end = row % 2 == 0 ? row : Rows - row + 1;
            sheet.Cell(row, 3).Formula($"SUM($A$1:A{end})");
            sheet.Cell(row, 4).Formula($"MAX(A$300:A{Math.Max(end, 300)})");
            sheet.Cell(row, 5).Formula($"SUM($A$1:$B${Rows})");
            sheet.Cell(row, 6).Formula($"MIN($A$1:$B${Rows})");
        }

        document.Calculate();

        double everything = 0, smallest = double.PositiveInfinity;
        for (int row = 1; row <= Rows; row++) {
            everything += values[row];
            everything += values[row] * 2;
            smallest = Math.Min(smallest, values[row] * 2);
        }
        for (int row = 1; row <= Rows; row++) {
            int end = row % 2 == 0 ? row : Rows - row + 1;
            Assert.Equal(values.Skip(1).Take(end).Aggregate(0d, (sum, value) => sum + value), Number(row, 3));
            Assert.Equal(values.Skip(300).Take(Math.Max(end, 300) - 299).Max(), Number(row, 4));
            Assert.Equal(everything, Number(row, 5));
            Assert.Equal(smallest, Number(row, 6));
        }

        // A value changed after the pass is read again by the next one.
        sheet.Cell(1, 1).Value(values[1] + 1000);
        document.Calculate();
        Assert.Equal(everything + 3000, Number(9, 5), 6);

        double Number(int row, int column) {
            Assert.True(sheet.TryGetCellText(row, column, out string text));
            return double.Parse(text, System.Globalization.CultureInfo.InvariantCulture);
        }
    }

    [Fact]
    public void PdfExportLimitsUsedCellsAndTheSpanOfEmptyOnes() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("First");
        sheet.Cell(40, 5).Value("Last");

        Assert.NotEmpty(document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 25 }).ToBytes());
        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 24 }).ToBytes());

        for (int row = 1; row <= 30; row++) sheet.Cell(row, 2).Value("Used");
        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 31 }).ToBytes());
        Assert.NotEmpty(document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 32 }).ToBytes());
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, 60_001, 200)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, 50_001, 40)]
    public void PdfExportRefusesHugeAlmostEmptyRangesByDefault(ExcelPdfWorksheetLayoutMode layout, int lastRow, int lastColumn) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("First");
        sheet.Cell(lastRow, lastColumn).Value("Last");

        var error = Assert.Throws<OfficeLimitExceededException>(() => document.ToPdf(new ExcelPdfExportOptions { WorksheetLayout = layout }));

        Assert.Contains("used or empty", error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("$1")]
    [InlineData("$1 r=\"1\"")]
    public void PdfExportCountsCellsWithoutAReference(string cell) {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        for (int row = 1; row <= 4; row++) sheet.Cell(row, 1).Value(row);
        sheet.PageSetup.PrintArea = "A1:A4";
        var workbook = new MemoryStream();
        created.Save(workbook);
        using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream part = Assert.Single(package.Entries, entry => entry.FullName.Contains("worksheets/sheet")).Open();
            string xml = new StreamReader(part).ReadToEnd();
            string bare = System.Text.RegularExpressions.Regex.Replace(xml, "(<(?:x:)?c) r=\"A[1-4]\"", cell);
            Assert.NotEqual(xml, bare);
            part.SetLength(0);
            using var writer = new StreamWriter(part);
            writer.Write(bare);
        }

        workbook.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(workbook);
        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 3 }).ToBytes());
        Assert.NotEmpty(document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 4 }).ToBytes());
    }

    [Fact]
    public void PdfExportCountsRepeatedTitlesBesideHiddenRows() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 15; row++) {
            for (int column = 1; column <= 10; column++) sheet.Cell(row, column).Value("Title");
        }
        sheet.Cell(101, 1).Value("Body");
        for (int row = 102; row <= 180; row++) sheet.SetRowHidden(row, true);
        sheet.PageSetup.PrintArea = "A101:J180";
        sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 15, firstColumn: null, lastColumn: null);

        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 150 }).ToBytes());
        Assert.NotEmpty(document.ToPdf(new ExcelPdfExportOptions { MaxMaterializedWorksheetCells = 151 }).ToBytes());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void PivotRefusesAnAlmostEmptyTableThatIsNotInTheSheetYet(bool grouped, bool savesRecords) {
        const int Rows = 100_000, Fields = 101;
        string[] headers = Enumerable.Range(1, Fields).Select(field => "Field" + field).ToArray();
        IReadOnlyDictionary<string, object?> row = new System.Collections.ObjectModel.ReadOnlyDictionary<string, object?>(
            headers.ToDictionary(header => header, header => header == "Field1" ? (object?)1d : null));
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.InsertObjects(Enumerable.Repeat(row, Rows).ToList());

        InvalidOperationException error = Assert.Throws<InvalidOperationException>(() =>
            sheet.AddPivotTable("A1:" + sheet.Cell(Rows + 1, Fields).Address, "DA2", new ExcelPivotTableOptions {
                RowFields = savesRecords ? headers.Take(11).ToArray() : headers,
                SaveSourceData = savesRecords,
                Groupings = grouped ? new[] { ExcelPivotGrouping.Number("Field1", 10d) } : Array.Empty<ExcelPivotGrouping>(),
                DataFields = new[] { new ExcelPivotDataField("Field1", ExcelPivotDataFunction.Sum, "Total") }
            }));
        Assert.Contains("10100000 cells", error.Message);
    }

    /// <summary>Counting reads only some rows of a wide sparse table, which must not make the others look empty.</summary>
    [Theory]
    [InlineData(2, true)]
    [InlineData(1, false)]
    public void PivotCountsTheValuesOfRowsItDoesNotRead(int valuesInEachRow, bool isEnough) {
        var source = new SparseSource(valuesInEachRow);
        Assert.Equal(isEnough, ExcelSheet.CountValues(source, 0, source.RowCount - 1, 0, source.ColumnCount - 1, enough: 1_500) >= 1_500);
        Assert.InRange(source.Lookups, 1, 1_500 * 64);
    }

    private sealed class SparseSource : IExcelSheetTabularRowSource {
        private readonly int _values;
        internal SparseSource(int values) => _values = values;
        internal int Lookups { get; private set; }
        public int ColumnCount => 100;
        public int RowCount => 1_000;
        public string GetColumnName(int index) => "Field" + index;
        public Type GetColumnType(int index) => typeof(object);
        public object? GetValue(int rowIndex, int columnIndex) {
            Lookups++;
            return columnIndex < _values ? 1d : null;
        }
        public bool TryGetBufferedRow(int rowIndex, out object?[]? values) {
            values = null;
            return false;
        }
        public bool TryGetFlatValues(out object?[] values, out int columnCount) {
            values = Array.Empty<object?>();
            columnCount = 0;
            return false;
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData("A1:A10050")]
    public void DataReaderOpensAnXlsbWorkbookWithMoreThanTenThousandLinks(string? range) {
        const int Links = 10_050;
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= Links; row++) sheet.SetHyperlink(row, 1, "https://example.org/" + row, display: "Link");
        byte[] workbook = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using ExcelWorkbookDataReader reader = ExcelDocument.OpenReader(new MemoryStream(workbook), new ExcelReaderOptions { HasHeaderRow = false, A1Range = range });
        int rows = 0;
        while (reader.Read()) rows++;
        Assert.Equal(Links, rows);
    }

    [Fact]
    public void XlsbRecordTakesTheMemoryOfItsBytesNotOfItsClaimedSize() {
        // A table record of 268,435,455 bytes that isn't there.
        byte[] claim = { 0x01, 0xff, 0xff, 0xff, 0x7f, 1, 2, 3 };
#if NET
        long before = GC.GetAllocatedBytesForCurrentThread();
#endif
        Assert.Throws<EndOfStreamException>(() => XlsbRecordReader.TryRead(new MemoryStream(claim), int.MaxValue, out _));
#if NET
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < 8 * 1024 * 1024);
#endif

        byte[] data = Enumerable.Range(0, 3_000_000).Select(index => (byte)(index * 31)).ToArray();
        byte[] record = new byte[] { 0x01, 0xc0, 0x8d, 0xb7, 0x01 }.Concat(data).ToArray();
        Assert.True(XlsbRecordReader.TryRead(new MemoryStream(record), int.MaxValue, out XlsbRecord read));
        Assert.Equal(data, read.Data);
    }
}
